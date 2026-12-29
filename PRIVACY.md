# Privacy

ExcelMedic processes documents locally. It has no sign-in, analytics, advertising SDK, remote repair service, update checker or model endpoint. Opening a network location or saving to a synchronised folder can still involve other services configured by the user or operating system.

Preferences are written to `%LOCALAPPDATA%\ExcelMedic\preferences.txt`. Recent file paths persist only when enabled. Disable the option in Settings to remove the stored list. Session history and the pseudonym map are held in memory. The operating system may keep file-dialog history, clipboard data, crash dumps and temporary or paged data.

Treat workflows, output names, original workbooks and detailed reports as sensitive. General reports omit source values by default. A CLI recovery report includes them. A full XLSX package may retain earlier shared strings, metadata, formulas and links. Data-only export omits package objects but may make previously hidden content visible.

Masking conceals selected characters. Pseudonyms replace matching strings consistently within an operation and preserve relationships between records. A person may still be recognisable from other fields. Neither technique establishes irreversible anonymisation. Review the exported data and any linked reports before sharing.
