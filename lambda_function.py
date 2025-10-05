import os
import json
from sharepoint_client import SharePointClient
from s3_uploader import S3Uploader


def lambda_handler(event, context):
    """
    AWS Lambda handler function
    
    Event structure:
    {
        "folder_path": "root" or folder_id (optional, default: "root"),
        "s3_bucket": "my-bucket-name",
        "s3_prefix": "optional/prefix/path" (optional, default: ""),
        "s3_region": "us-east-1" (optional, default: "us-east-1")
    }
    
    Environment variables required:
    - TENANT_ID: Azure AD tenant ID
    - CLIENT_ID: Azure AD application client ID
    - CLIENT_SECRET: Azure AD application client secret
    - SHAREPOINT_URL: SharePoint site URL
    """
    
    try:
        # Get configuration from event and environment
        folder_path = event.get('folder_path', 'root')
        s3_bucket = event.get('s3_bucket')
        s3_prefix = event.get('s3_prefix', '')
        s3_region = event.get('s3_region', 'us-east-1')
        
        if not s3_bucket:
            return {
                'statusCode': 400,
                'body': json.dumps({'error': 's3_bucket is required in event'})
            }
        
        # Get SharePoint credentials from environment
        tenant_id = os.getenv('TENANT_ID')
        client_id = os.getenv('CLIENT_ID')
        client_secret = os.getenv('CLIENT_SECRET')
        site_url = os.getenv('SHAREPOINT_URL')
        
        if not all([tenant_id, client_id, client_secret, site_url]):
            return {
                'statusCode': 500,
                'body': json.dumps({'error': 'Missing required environment variables'})
            }
        
        # Initialize clients
        print(f"Initializing SharePoint client for site: {site_url}")
        sp_client = SharePointClient(tenant_id, client_id, client_secret)
        
        print(f"Initializing S3 uploader for bucket: {s3_bucket}")
        s3_uploader = S3Uploader(s3_bucket, s3_region)
        
        # Get site and drive IDs
        site_id = sp_client.get_site_id(site_url)
        drive_id = sp_client.get_drive_id(site_id)
        
        print(f"Site ID: {site_id}, Drive ID: {drive_id}")
        
        # Stream files from SharePoint to S3
        print(f"Starting file transfer from SharePoint to S3")
        files_generator = sp_client.download_folder_recursive(
            site_id, 
            drive_id, 
            folder_path, 
            s3_prefix
        )
        
        result = s3_uploader.upload_multiple_files(files_generator)
        
        return {
            'statusCode': 200,
            'body': json.dumps({
                'message': 'Transfer completed',
                'uploaded': result['uploaded'],
                'failed': result['failed'],
                'success': result['success']
            })
        }
        
    except Exception as e:
        print(f"Error: {str(e)}")
        return {
            'statusCode': 500,
            'body': json.dumps({'error': str(e)})
        }


