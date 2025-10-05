#!/bin/bash

# Deploy script for AWS Lambda
# This creates a deployment package with all necessary files and dependencies

echo "Creating Lambda deployment package..."

# Create clean package directory
rm -rf package lambda_function.zip
mkdir package

# Install dependencies
echo "Installing dependencies..."
pip install -r requirements.txt -t package/

# Copy source files
echo "Adding source files..."
cp lambda_function.py package/
cp sharepoint_client.py package/
cp s3_uploader.py package/

# Create zip file
echo "Creating zip file..."
cd package
zip -r ../lambda_function.zip . -q
cd ..

# Cleanup
rm -rf package
