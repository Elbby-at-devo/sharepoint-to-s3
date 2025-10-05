# SharePoint to AWS S3 Sync

Sync files from SharePoint to AWS S3 - optimized for AWS Lambda deployment.

## Features

- **Stream directly to S3** - No local storage needed
- **Lambda-ready** - Designed for serverless deployment
- **Simple configuration** - Environment variables only
- **Recursive folder sync** - Automatically handles nested folders

## Quick Start (Local)

1. Install dependencies:
```bash
pip install requests boto3 python-dotenv
```

2. Create `.env` file:
```env
TENANT_ID=your-tenant-id
CLIENT_ID=your-client-id
CLIENT_SECRET=your-client-secret
SHAREPOINT_URL=https://yourtenant.sharepoint.com/sites/yoursite
S3_BUCKET=your-bucket-name
S3_PREFIX=optional/prefix
S3_REGION=us-east-1
FOLDER_PATH=root
```

3. Run:
```bash
python main.py
```

## AWS Lambda Deployment

### 1. Package Dependencies

```bash
pip install -t package requests boto3
cd package
zip -r ../lambda_function.zip .
cd ..
zip -g lambda_function.zip lambda_function.py sharepoint_client.py s3_uploader.py
```

### 2. Create Lambda Function

- Runtime: Python 3.9+
- Handler: `lambda_function.lambda_handler`
- Timeout: 5 minutes (adjust based on file sizes)
- Memory: 512 MB (adjust based on needs)

### 3. Set Environment Variables

In Lambda console, add:
- `TENANT_ID`
- `CLIENT_ID`
- `CLIENT_SECRET`
- `SHAREPOINT_URL`

### 4. Configure IAM Role

Lambda needs S3 permissions:
```json
{
  "Version": "2012-10-17",
  "Statement": [
    {
      "Effect": "Allow",
      "Action": [
        "s3:PutObject",
        "s3:PutObjectAcl"
      ],
      "Resource": "arn:aws:s3:::your-bucket-name/*"
    }
  ]
}
```

### 5. Invoke Lambda

Event payload:
```json
{
  "s3_bucket": "my-bucket",
  "s3_prefix": "sharepoint-files",
  "s3_region": "us-east-1",
  "folder_path": "root"
}
```

## Environment Variables

### Required
- `TENANT_ID`: Azure AD tenant ID
- `CLIENT_ID`: Azure AD application client ID  
- `CLIENT_SECRET`: Azure AD application client secret
- `SHAREPOINT_URL`: SharePoint site URL
- `S3_BUCKET`: S3 bucket name (or pass in Lambda event)

### Optional
- `S3_PREFIX`: S3 prefix/folder path (default: "")
- `S3_REGION`: AWS region (default: "us-east-1")
- `FOLDER_PATH`: SharePoint folder to sync (default: "root")

## Architecture

- **sharepoint_client.py**: Handles SharePoint authentication and file streaming
- **s3_uploader.py**: Uploads file content directly to S3
- **lambda_function.py**: AWS Lambda handler
- **main.py**: Local execution script

## Key Benefits for Lambda

1. **No local storage** - Streams files directly from SharePoint to S3
2. **Memory efficient** - Processes one file at a time
3. **Stateless** - No cleanup needed between invocations
4. **Simple** - Minimal dependencies and straightforward code
