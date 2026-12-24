# Contributing

Thanks for helping improve **Workpaper Verifier**.

## Before Opening a Pull Request

1. Never commit real client workpapers, personal paths, or sensitive document contents. Use synthetic fixtures only.
2. Run the regression suite locally:

```powershell
python -m unittest discover -s tests -p "test_*.py"
```

3. Keep checks deterministic (`Decimal` for monetary tie-outs) and avoid adding unnecessary network or runtime dependencies.

## License

By contributing, you agree that your contributions will be licensed under the [MIT License](LICENSE).
