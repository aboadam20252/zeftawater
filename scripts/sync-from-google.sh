#!/bin/bash
# مزامنة Google Apps Script → src/
cd "$(dirname "$0")/../src"
echo "📥 Pulling from Google Apps Script..."
clasp pull
echo "✅ Done"
