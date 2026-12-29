# Open Menu Bridge

A small, independent open-source CLI for converting **merchant-provided** CSV, JSON, or saved HTML containing Schema.org `MenuItem` JSON-LD into a GoOrder-style 19-column product workbook. It creates a `Products` tab and a `Source Review` tab. No website login, crawling, or live-store publishing is performed.

This is an early, functional release. It is not affiliated with GoOrder or Anthropic. Verify the import schema against the target dashboard before using a workbook in production.

## Install and run

```bash
python -m pip install -e .
open-menu-bridge examples/sample_menu.csv --store "Sample Kitchen" --output menu.xlsx
```

For JSON input, provide an array of objects with `title`, `category`, `price`, and `currency: "AED"`. Optional fields are `description` and a direct HTTP(S) `image_url`. For HTML input, save a page you have permission to use, with Schema.org `MenuSection` / `MenuItem` JSON-LD and `offers.price` / `offers.priceCurrency: "AED"`.

```bash
open-menu-bridge merchant-menu.html --store "Exact Store Title" --output menu.xlsx
```

Invalid or incomplete JSON-LD items are listed in `Source Review`; if none can be extracted, the CLI fails without producing an empty workbook. CSV and JSON inputs fail on a malformed row so problems are corrected at source. Discounts, stock, status, restaurant classification, modifiers, and prescription flags remain empty when not supplied and verified. The CLI does not infer tax, convert currencies, download images, or invent missing menu options.

## Run tests

```bash
python -m unittest discover -s tests -v
```

## Project direction

- Add import adapters for merchant-owned exports from other marketplaces.
- Add explicit modifier group support after testing the target import semantics.
- Add a schema validation report with row references and documented import behavior.
- Add generic normalized JSON and more marketplace exporters through contributions.

Contributions are welcome. Open an issue with a reproducible sample using fictional or authorized merchant data. See [CONTRIBUTING.md](CONTRIBUTING.md).

## License

MIT. See [LICENSE](LICENSE).
