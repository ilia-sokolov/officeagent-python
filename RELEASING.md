# Documentation and release checks

1. Check the README and home page against the [OfficeAgent feature table](https://ilia-sokolov.github.io/OfficeAgent.NET/#choose-by-task). Confirm storage, rendering and calculation requirements on the actual release.
2. Compare `contract/library-contract.json` with the matching .NET source. Run `python scripts/generate_contract.py --check` and check the legacy and current engine handshakes. Engine 1.5.0 reports the original digest before the launch command correction.
3. Run `python scripts/generate_reference.py --check`, `python -m mkdocs build --strict` and `python -m pytest tests` with the guide dependencies and a calculation-enabled engine. Verify the saved Excel cache and fallback separately. Test the Colab notebooks against PyPI.
4. Run `python scripts/package_claude.py` and `python scripts/package_openai.py --check-marketplace`. Check the skill descriptions, versions and approved sample list. The local-only directory submission has a separate version and review cycle.
5. Check the wheel and source archive. After an approved release, compare the installed task catalog, site downloads, `llms.txt` and CLI examples. Open the slide and storage guides from both sites. Keep private evaluation results out of distributions and logs.
