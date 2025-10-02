# python-sharepoint-files-to-aws-s3
Using Python to download files from SharePoint and upload to AWS S3 bucket
Using Python 3.8.5 should work with python 3.7 and above

## Usage

The script now supports flexible folder downloading with command-line arguments:

### List available folders and files
```bash
python main.py --list
```

### List available pages
```bash
python main.py --list-pages
```

### Download a specific folder
```bash
python main.py --folder "My Documents" --output "downloaded_files"
```

### Download SharePoint site pages
```bash
python main.py --pages --output "site_pages"
```

### Download root directory contents
```bash
python main.py --output "root_contents"
```

### Command line options:
- `--folder` or `-f`: Specify the folder name to download
- `--output` or `-o`: Specify local directory to save files (default: "data")
- `--list` or `-l`: List available folders and files without downloading
- `--pages` or `-p`: Download SharePoint site pages
- `--list-pages`: List available pages without downloading

### Environment variables required:
- `TENANT_ID`: Your Azure AD tenant ID
- `CLIENT_ID`: Your Azure AD application client ID  
- `CLIENT_SECRET`: Your Azure AD application client secret
- `SHAREPOINT_URL`: The SharePoint site URL