import requests
import os
import dotenv
import argparse
import sys

dotenv.load_dotenv()

class SharePointClient:
    def __init__(self, tenant_id, client_id, client_secret, resource_url):
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.client_secret = client_secret
        self.resource_url = resource_url
        self.base_url = f"https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
        self.headers = {'Content-Type': 'application/x-www-form-urlencoded'}
        self.access_token = self.get_access_token()  # Initialize and store the access token upon instantiation

    def get_access_token(self):
        # Body for the access token request
        body = {
            'grant_type': 'client_credentials',
            'client_id': self.client_id,
            'client_secret': self.client_secret,
            'scope': self.resource_url + '.default'
        }
        response = requests.post(self.base_url, headers=self.headers, data=body)
        return response.json().get('access_token')  # Extract access token from the response

    def get_site_id(self, site_url):
        # Build URL to request site ID
        host_url = site_url.replace('https://', '').split('/')[0]
        site_name = site_url.replace('https://', '').split('/')[2]
        print("Host URL:", host_url)
        
        # Try root site first
        root_url = f'https://graph.microsoft.com/v1.0/sites/{host_url}:/'
        print("Testing root site URL:", root_url)
        
        response = requests.get(root_url, headers={'Authorization': f'Bearer {self.access_token}'})
        print("Root site response:", response.json())
        
        if response.status_code == 200:
            print("Root site accessible!")
            # Now try the specific site
            full_url = f'https://graph.microsoft.com/v1.0/sites/{host_url}:/sites/{site_name}'
            print("Specific site URL:", full_url)
            
            response = requests.get(full_url, headers={'Authorization': f'Bearer {self.access_token}'})
            print("Specific site response:", response.json())
            
            if response.status_code == 200:
                return response.json().get('id')
            else:
                print(f"Specific site error: {response.status_code} - {response.text}")
                return None
        else:
            print(f"Root site error: {response.status_code} - {response.text}")
            return None

    def get_drive_id(self, site_id):
        # Retrieve drive IDs and names associated with a site
        drives_url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives'
        response = requests.get(drives_url, headers={'Authorization': f'Bearer {self.access_token}'})
        drives = response.json().get('value', [])
        return [(drive['id'], drive['name']) for drive in drives]

    def get_folder_content(self, site_id, drive_id, folder_path='root'):
        # Get the contents of a folder
        if folder_path == 'root':
            folder_url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/root/children'
        else:
            folder_url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/items/{folder_path}/children'
        
        response = requests.get(folder_url, headers={'Authorization': f'Bearer {self.access_token}'})
        items_data = response.json()
        rootdir = []
        if 'value' in items_data:
            for item in items_data['value']:
                # Include item type information
                item_type = 'folder' if 'folder' in item else 'file'
                rootdir.append((item['id'], item['name'], item_type))
        return rootdir
    
    # Recursive function to browse folders
    def list_folder_contents(self, site_id, drive_id, folder_id, level=0):
        # Get the contents of a specific folder
        folder_contents_url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/items/{folder_id}/children'
        contents_headers = {'Authorization': f'Bearer {self.access_token}'}
        contents_response = requests.get(folder_contents_url, headers=contents_headers)
        folder_contents = contents_response.json()

        items_list = []  # List to store information

        if 'value' in folder_contents:
            for item in folder_contents['value']:
                if 'folder' in item:
                    # Add folder to list
                    items_list.append({'name': item['name'], 'type': 'Folder', 'mimeType': None})
                    # Recursive call for subfolders
                    items_list.extend(self.list_folder_contents(site_id, drive_id, item['id'], level + 1))
                elif 'file' in item:
                    # Add file to the list with its mimeType
                    items_list.append({'name': item['name'], 'type': 'File', 'mimeType': item['file']['mimeType']})

        return items_list
    
    def download_file(self, download_url, local_path, file_name):
        headers = {'Authorization': f'Bearer {self.access_token}'}
        response = requests.get(download_url, headers=headers)
        if response.status_code == 200:
            full_path = os.path.join(local_path, file_name)
            with open(full_path, 'wb') as file:
                file.write(response.content)
            print(f"File downloaded: {full_path}")
        else:
            print(f"Failed to download {file_name}: {response.status_code} - {response.reason}")
    
    def download_single_file(self, site_id, drive_id, file_id, file_name, local_path):
        """Download a single file by its ID"""
        download_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/items/{file_id}/content"
        self.download_file(download_url, local_path, file_name)
    
    def download_folder_contents(self, site_id, drive_id, folder_id, local_folder_path, level=0):
        # Recursively download all contents from a folder
        folder_contents_url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/items/{folder_id}/children'
        contents_headers = {'Authorization': f'Bearer {self.access_token}'}
        contents_response = requests.get(folder_contents_url, headers=contents_headers)
        folder_contents = contents_response.json()

        if 'value' in folder_contents:
            for item in folder_contents['value']:
                if 'folder' in item:
                    new_path = os.path.join(local_folder_path, item['name'])
                    if not os.path.exists(new_path):
                        os.makedirs(new_path)
                    self.download_folder_contents(site_id, drive_id, item['id'], new_path, level + 1)  # Recursive call for subfolders
                elif 'file' in item:
                    file_name = item['name']
                    file_download_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/items/{item['id']}/content"
                    self.download_file(file_download_url, local_folder_path, file_name)
    
    def get_site_pages(self, site_id):
        """Get all pages from a SharePoint site"""
        # Try different endpoints for pages
        endpoints_to_try = [
            f'https://graph.microsoft.com/v1.0/sites/{site_id}/pages',
            f'https://graph.microsoft.com/v1.0/sites/{site_id}/sites',
            f'https://graph.microsoft.com/v1.0/sites/{site_id}/lists'
        ]
        
        for pages_url in endpoints_to_try:
            response = requests.get(pages_url, headers={'Authorization': f'Bearer {self.access_token}'})
            
            if response.status_code == 200:
                pages_data = response.json()
                
                pages = []
                if 'value' in pages_data:
                    for item in pages_data['value']:
                        # Handle different response formats
                        if 'title' in item or 'displayName' in item:
                            # Extract publish state from publishingState object
                            publish_state = 'unknown'
                            if 'publishingState' in item and isinstance(item['publishingState'], dict):
                                publish_state = item['publishingState'].get('level', 'unknown')
                            
                            pages.append({
                                'id': item['id'],
                                'name': item.get('title') or item.get('displayName', 'Untitled'),
                                'webUrl': item.get('webUrl', ''),
                                'lastModifiedDateTime': item.get('lastModifiedDateTime', ''),
                                'publishState': publish_state
                            })
                return pages
            else:
                print(f"Endpoint failed: {response.status_code} - {response.text[:200]}")
        
        print("All page endpoints failed")
        return []
    
    def download_page_content(self, site_id, page_id, page_name, local_path, page_data=None):
        """Download a SharePoint page content"""
        try:
            # Create a safe filename
            safe_name = "".join(c for c in page_name if c.isalnum() or c in (' ', '-', '_')).rstrip()
            safe_name = safe_name.replace(' ', '_')
            
            # Save page metadata first
            if page_data:
                metadata_path = os.path.join(local_path, f"{safe_name}_metadata.json")
                with open(metadata_path, 'w', encoding='utf-8') as f:
                    import json
                    f.write(json.dumps(page_data, indent=2))
                print(f"Page metadata saved: {metadata_path}")
            
            # Try to get page content using different approaches
            success = False
            
            # Method 1: Try to get page as file from drive
            try:
                # Look for the page file in the SitePages library
                drives_url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives'
                drives_response = requests.get(drives_url, headers={'Authorization': f'Bearer {self.access_token}'})
                
                if drives_response.status_code == 200:
                    drives_data = drives_response.json()
                    for drive in drives_data.get('value', []):
                        if 'SitePages' in drive.get('name', ''):
                            drive_id = drive['id']
                            
                            # Search for the page file by name
                            search_url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/root/search(q=\'{page_name}\')'
                            search_response = requests.get(search_url, headers={'Authorization': f'Bearer {self.access_token}'})
                            
                            if search_response.status_code == 200:
                                search_data = search_response.json()
                                for item in search_data.get('value', []):
                                    if item.get('name', '').endswith('.aspx'):
                                        # Download the .aspx file
                                        file_url = f"https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/items/{item['id']}/content"
                                        file_response = requests.get(file_url, headers={'Authorization': f'Bearer {self.access_token}'})
                                        
                                        if file_response.status_code == 200:
                                            aspx_path = os.path.join(local_path, f"{safe_name}.aspx")
                                            with open(aspx_path, 'wb') as f:
                                                f.write(file_response.content)
                                            print(f"Page file downloaded: {aspx_path}")
                                            success = True
                                            break
                            break
            except Exception as e:
                print(f"Method 1 failed: {str(e)}")
            
            # Method 2: Save page info and web URL for manual access
            if not success and page_data:
                info_path = os.path.join(local_path, f"{safe_name}_info.txt")
                with open(info_path, 'w', encoding='utf-8') as f:
                    f.write(f"Page: {page_name}\n")
                    f.write(f"ID: {page_id}\n")
                    f.write(f"Web URL: {page_data.get('webUrl', 'N/A')}\n")
                    f.write(f"Last Modified: {page_data.get('lastModifiedDateTime', 'N/A')}\n")
                    f.write(f"Publish State: {page_data.get('publishState', 'N/A')}\n")
                    f.write(f"Description: {page_data.get('description', 'N/A')}\n")
                print(f"Page info saved: {info_path}")
                success = True
            
            return success
                
        except Exception as e:
            print(f"Error downloading page {page_name}: {str(e)}")
            return False
    
    def download_all_pages(self, site_id, local_path):
        """Download all pages from a SharePoint site"""
        pages = self.get_site_pages(site_id)
        
        if not pages:
            print("No pages found or failed to retrieve pages.")
            return
        
        print(f"Found {len(pages)} pages:")
        for page in pages:
            print(f"  - {page['name']} ({page['publishState']})")
        
        # Create pages subdirectory
        pages_path = os.path.join(local_path, "pages")
        if not os.path.exists(pages_path):
            os.makedirs(pages_path)
        
        # Download each page
        for page in pages:
            print(f"Downloading page: {page['name']}")
            self.download_page_content(site_id, page['id'], page['name'], pages_path, page)
        
        print("Pages download completed!")

    def test_token(self):
        """Test if the access token works with client credentials flow"""
        # Use an endpoint that works with application permissions
        test_url = "https://graph.microsoft.com/v1.0/sites/root"
        response = requests.get(test_url, headers={'Authorization': f'Bearer {self.access_token}'})
        print(f"Token test - Status: {response.status_code}")
        if response.status_code != 200:
            print(f"Token test - Response: {response.text[:200]}...")
        return response.status_code == 200

def find_folder_by_name(client, site_id, drive_id, folder_name, parent_folder_id='root'):
    """Find a folder by name in the SharePoint drive"""
    if parent_folder_id == 'root':
        # Get root folder contents
        folder_content = client.get_folder_content(site_id, drive_id)
        for item_id, name, item_type in folder_content:
            if name == folder_name and item_type == 'folder':
                return item_id
    else:
        # Search in specific folder
        folder_content = client.get_folder_content(site_id, drive_id, parent_folder_id)
        for item_id, name, item_type in folder_content:
            if name == folder_name and item_type == 'folder':
                return item_id
    return None

def main():
    # Parse command line arguments
    parser = argparse.ArgumentParser(description='Download files and pages from SharePoint')
    parser.add_argument('--folder', '-f', type=str, help='Name of the folder to download (if not specified, downloads root directory)')
    parser.add_argument('--output', '-o', type=str, default='data', help='Local directory to save downloaded files (default: data)')
    parser.add_argument('--list', '-l', action='store_true', help='List available folders without downloading')
    parser.add_argument('--pages', '-p', action='store_true', help='Download SharePoint site pages')
    parser.add_argument('--list-pages', action='store_true', help='List available pages without downloading')
    
    args = parser.parse_args()
    
    tenant_id = os.getenv('TENANT_ID')
    client_id = os.getenv('CLIENT_ID')
    client_secret = os.getenv('CLIENT_SECRET')
    site_url = os.getenv('SHAREPOINT_URL')
    resource = 'https://graph.microsoft.com/'

    if not all([tenant_id, client_id, client_secret, site_url]):
        print("Error: Missing required environment variables (TENANT_ID, CLIENT_ID, CLIENT_SECRET, SHAREPOINT_URL)")
        sys.exit(1)

    client = SharePointClient(tenant_id, client_id, client_secret, resource)
    
    # Test if token works
    if not client.test_token():
        print("Access token is invalid. Check your credentials and permissions.")
        return

    site_id = client.get_site_id(site_url)
    print(f"Site URL: {site_url}")
    print(f"Site ID: {site_id}")

    if not site_id:
        print("Failed to get site ID. Check permissions and site access.")
        return

    drive_info = client.get_drive_id(site_id)
    print(f"Available drives: {drive_info}")

    if not drive_info:
        print("No drives found.")
        return

    drive_id = drive_info[0][0]  # Use the first drive ID
    
    if args.list:
        # List available folders and files
        print("\nAvailable items in root directory:")
        folder_content = client.get_folder_content(site_id, drive_id)
        for item_id, name, item_type in folder_content:
            print(f"  - {name} ({item_type})")
        return
    
    if args.list_pages:
        # List available pages
        print("\nAvailable pages in SharePoint site:")
        pages = client.get_site_pages(site_id)
        if pages:
            for page in pages:
                print(f"  - {page['name']} ({page['publishState']})")
        else:
            print("No pages found.")
        return
    
    if args.folder:
        # Download specific folder
        print(f"\nLooking for folder: {args.folder}")
        folder_id = find_folder_by_name(client, site_id, drive_id, args.folder)
        
        if not folder_id:
            print(f"Folder '{args.folder}' not found in root directory.")
            print("Available folders:")
            folder_content = client.get_folder_content(site_id, drive_id)
            for item_id, name, item_type in folder_content:
                if item_type == 'folder':
                    print(f"  - {name}")
            return
        
        print(f"Found folder '{args.folder}' with ID: {folder_id}")
        print(f"Downloading contents to: {args.output}")
        
        # Create output directory
        if not os.path.exists(args.output):
            os.makedirs(args.output)
            
        client.download_folder_contents(site_id, drive_id, folder_id, args.output)
        print("Download completed!")
        
    elif args.pages:
        # Download pages only
        print(f"\nDownloading SharePoint pages to: {args.output}")
        
        # Create output directory
        if not os.path.exists(args.output):
            os.makedirs(args.output)
            
        client.download_all_pages(site_id, args.output)
        
    else:
        # Download root directory contents
        print(f"\nDownloading root directory contents to: {args.output}")
        
        # Create output directory
        if not os.path.exists(args.output):
            os.makedirs(args.output)
        
        # Get root folder content and download each item
        folder_content = client.get_folder_content(site_id, drive_id)
        print(f"Root directory contains {len(folder_content)} items:")
        
        for item_id, item_name, item_type in folder_content:
            print(f"  - {item_name} ({item_type})")
            
        # Download all root directory contents
        for item_id, item_name, item_type in folder_content:
            if item_type == 'file':
                # Download individual file
                print(f"Downloading file: {item_name}")
                client.download_single_file(site_id, drive_id, item_id, item_name, args.output)
            elif item_type == 'folder':
                # Download folder contents
                print(f"Downloading folder: {item_name}")
                folder_path = os.path.join(args.output, item_name)
                if not os.path.exists(folder_path):
                    os.makedirs(folder_path)
                client.download_folder_contents(site_id, drive_id, item_id, folder_path)
        
        print("Root directory download completed!")

if __name__ == "__main__":
    main()

