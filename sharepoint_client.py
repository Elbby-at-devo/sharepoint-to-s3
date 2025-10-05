import requests
import os


class SharePointClient:
    def __init__(self, tenant_id, client_id, client_secret):
        self.tenant_id = tenant_id
        self.client_id = client_id
        self.client_secret = client_secret
        self.access_token = self._get_access_token()

    def _get_access_token(self):
        """Get access token from Azure AD"""
        url = f"https://login.microsoftonline.com/{self.tenant_id}/oauth2/v2.0/token"
        body = {
            'grant_type': 'client_credentials',
            'client_id': self.client_id,
            'client_secret': self.client_secret,
            'scope': 'https://graph.microsoft.com/.default'
        }
        response = requests.post(url, data=body)
        response.raise_for_status()
        return response.json()['access_token']

    def _get_auth_headers(self):
        """Get authorization headers"""
        return {'Authorization': f'Bearer {self.access_token}'}

    def get_site_id(self, site_url):
        """Get SharePoint site ID from URL"""
        host_url = site_url.replace('https://', '').split('/')[0]
        site_name = site_url.replace('https://', '').split('/')[2]
        
        url = f'https://graph.microsoft.com/v1.0/sites/{host_url}:/sites/{site_name}'
        response = requests.get(url, headers=self._get_auth_headers())
        response.raise_for_status()
        return response.json()['id']

    def get_drive_id(self, site_id):
        """Get the first drive ID from a site"""
        url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives'
        response = requests.get(url, headers=self._get_auth_headers())
        response.raise_for_status()
        drives = response.json().get('value', [])
        return drives[0]['id'] if drives else None

    def list_items(self, site_id, drive_id, folder_path='root'):
        """List items in a folder"""
        if folder_path == 'root':
            url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/root/children'
        else:
            url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/items/{folder_path}/children'
        
        response = requests.get(url, headers=self._get_auth_headers())
        response.raise_for_status()
        return response.json().get('value', [])

    def get_file_content(self, site_id, drive_id, file_id):
        """Download file content as bytes (streaming)"""
        url = f'https://graph.microsoft.com/v1.0/sites/{site_id}/drives/{drive_id}/items/{file_id}/content'
        response = requests.get(url, headers=self._get_auth_headers(), stream=True)
        response.raise_for_status()
        return response.content

    def download_folder_recursive(self, site_id, drive_id, folder_id='root', path_prefix=''):
        """Generator that yields (s3_key, file_content) for all files in folder"""
        items = self.list_items(site_id, drive_id, folder_id)
        
        for item in items:
            item_name = item['name']
            item_id = item['id']
            s3_key = f"{path_prefix}/{item_name}" if path_prefix else item_name
            
            if 'folder' in item:
                # Recursively process subfolder
                yield from self.download_folder_recursive(site_id, drive_id, item_id, s3_key)
            elif 'file' in item:
                # Yield file content
                content = self.get_file_content(site_id, drive_id, item_id)
                yield (s3_key, content)
