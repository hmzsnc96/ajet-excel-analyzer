# Contributing to AJET Excel Analyzer

Thank you for your interest in contributing! This project showcases state-of-the-art performance using Rust + WebAssembly.

## 🚀 Quick Start

1. **Fork the repository**
2. **Clone your fork**
   ```bash
   git clone https://github.com/YOUR_USERNAME/ajet-excel-analyzer.git
   ```

3. **Install dependencies**
   ```bash
   # Rust & wasm-pack
   curl --proto '=https' --tlsv1.2 -sSf https://sh.rustup.rs | sh
   curl https://rustwasm.github.io/wasm-pack/installer/init.sh -sSf | sh

   # Node.js dependencies (for frontend)
   cd frontend && npm install
   ```

4. **Build WASM module**
   ```bash
   ./build.sh
   ```

## 📝 Code Style

### Rust
- Follow Rust standard style (`cargo fmt`)
- Run `cargo clippy` before committing
- Keep functions focused and well-documented

### TypeScript
- Use TypeScript strict mode
- Follow ESLint rules
- Prefer functional components

## 🧪 Testing

```bash
# Rust tests
cd parser
cargo test

# Frontend tests
cd frontend
npm test
```

## 🎯 Performance Guidelines

- **Target**: <1 second for 200K rows
- Profile with `cargo bench` before/after changes
- Memory efficiency is priority #2

## 📌 Pull Request Process

1. Create a feature branch (`git checkout -b feature/amazing-feature`)
2. Commit your changes (`git commit -m 'Add amazing feature'`)
3. Push to branch (`git push origin feature/amazing-feature`)
4. Open a Pull Request

## 💡 Ideas for Contribution

- [ ] Multi-threaded WASM parsing
- [ ] IndexedDB caching layer
- [ ] Advanced filtering algorithms
- [ ] PDF export functionality
- [ ] More visualization options
- [ ] Performance benchmarks

## 🐛 Bug Reports

Include:
- Operating system
- Browser version
- File size being parsed
- Error messages
- Steps to reproduce

## ⭐ Code of Conduct

Be respectful, collaborative, and focused on building the best performance tool possible!

---

**Built with ❤️ by hamza-120799**
