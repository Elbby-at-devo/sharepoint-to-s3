import boto3
from botocore.exceptions import ClientError


class S3Uploader:
    def __init__(self, bucket_name, region='us-east-1'):
        self.bucket_name = bucket_name
        self.s3_client = boto3.client('s3', region_name=region)

    def upload_file_content(self, content, s3_key):
        """Upload file content (bytes) directly to S3"""
        try:
            self.s3_client.put_object(
                Bucket=self.bucket_name,
                Key=s3_key,
                Body=content
            )
            return True
        except ClientError as e:
            print(f"Error uploading {s3_key}: {e}")
            return False

    def upload_multiple_files(self, files_generator):
        """Upload multiple files from a generator of (s3_key, content) tuples"""
        uploaded_count = 0
        failed_count = 0
        
        for s3_key, content in files_generator:
            print(f"Uploading: {s3_key}")
            if self.upload_file_content(content, s3_key):
                uploaded_count += 1
            else:
                failed_count += 1
        
        return {
            'uploaded': uploaded_count,
            'failed': failed_count,
            'success': failed_count == 0
        }
