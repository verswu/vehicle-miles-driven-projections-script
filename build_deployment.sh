#!/bin/bash
# Build deployment package for Samsara Functions

set -e

echo "Building deployment package for Samsara Functions..."

# Create a clean deployment directory
DEPLOY_DIR="deploy"
rm -rf "$DEPLOY_DIR"
mkdir -p "$DEPLOY_DIR"

# Copy source files
echo "Copying source files..."
cp main.py samsara.py requirements.txt "$DEPLOY_DIR/"

# Install dependencies into deploy directory
echo "Installing dependencies..."
uv pip install -r requirements.txt --target "$DEPLOY_DIR" --quiet

# Create zip from deploy directory
echo "Creating deployment.zip..."
cd "$DEPLOY_DIR"
zip -r ../deployment.zip . -x "*.pyc" "__pycache__/*" ".cache/*" "*.csv" "*.xlsx" ".env" "*.md" ".git/*" > /dev/null
cd ..

# Clean up
echo "Cleaning up..."
rm -rf "$DEPLOY_DIR"

echo "✓ Deployment package created: deployment.zip"
echo "  File size: $(du -h deployment.zip | cut -f1)"

