#!/bin/bash

# 🚀 AJET Excel Analyzer - Build Script
# Build Rust WASM parser with maximum optimization

set -e

echo "🦀 Building Rust WASM Parser..."
echo "================================"

# Navigate to parser directory
cd parser

# Build with release optimization
echo "📦 Compiling with release optimizations..."
wasm-pack build --target web --release

# Display build info
echo ""
echo "✅ Build complete!"
echo ""
echo "📊 Package info:"
ls -lh pkg/*.wasm
echo ""
echo "🎯 WASM module ready at: parser/pkg/"
echo ""
echo "Next steps:"
echo "1. cd frontend && npm install"
echo "2. npm run dev"
echo ""
echo "🚀 State-of-the-art performance achieved!"
