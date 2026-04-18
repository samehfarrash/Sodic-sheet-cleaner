# 💡 Tips for Reuse

- This prompt works on **any future export** from the same Salesforce report — the structure is consistent.
- If the row count changes (more/fewer units), the script self-adapts because it **scans dynamically** rather than hard-coding row numbers.
- If SODIC adds new projects, they'll be handled automatically by the "fill down" logic.
- The only thing that could break it is if Salesforce changes the report's export structure (e.g. moves the header to a different row or renames the "Subtotal"/"Count" labels).
