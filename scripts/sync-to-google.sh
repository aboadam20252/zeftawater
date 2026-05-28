#!/bin/bash
# مزامنة src/ → Google Apps Script
cd "$(dirname "$0")/../src"
echo "🚀 Pushing to Google Apps Script..."
clasp push
echo "✅ Done"
