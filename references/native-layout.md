# P01-C — Native worksheet layout / چیدمان اجرایی

Use the context-aware [visual identity](visual-identity.md) and [native formatting](native-formatting.md) first. The new `scripts/layout_engine.py` is a set of reusable native worksheet building blocks, not a compulsory dashboard template.

- Simple registers: one useful sheet where appropriate, native table, concise header, input and calculated cells visually distinguished. No dashboard just for decoration.
- Numerical reports: align figures and units; keep totals, source and approved inputs easy to find.
- Management dashboards: use only decision-relevant cards, with consistent gutters and a bounded chart area; labels and values remain live Excel formulas or links to validated results. The pilot uses eight existing production indicators and preserves their addresses. The card-slot planner supports zero cards and a bounded grid; callers must reserve enough rows before adding charts.
- Header: title and compact metadata (owner, product, machine, reporting scope). If authorized logo metadata supplies a local PNG/JPEG, embed the actual bytes proportionately in a reserved header area. No remote requests, links or fabricated logos. Reject missing, invalid, overly large or unsupported approved assets explicitly. A missing authorization uses owner text instead. Source provenance and authorization are the caller's responsibility.
- Navigation: actual internal worksheet links. Controls must use native validation and must drive the intended formulas. The small-list helper writes a genuine dropdown; longer lists should use a source range. Do not duplicate existing period/target controls or create decorative fake filters. In the production pilot these existing controls remain in the detailed report; dashboard links lead to that sheet. A general filter/report engine is P05.
- Set language direction, hide grid lines where useful, consistent tab color, reasonable zoom, margins, and print settings. Use pixel-based widths and formula-linked card cells. Native charts must fit the allocated grid. Ensure the full sheet is legible at normal zoom and printing does not make text too small.
- Keep source data accessible. Do not hide meaningful information or put technical helper ranges in the primary view. Existing reports and formulas should not be rewritten just to use these layout blocks.

Pilot command:

    python scripts/build_production.py demo-brand.xlsx --lang fa --calendar jalali --year 1405 --design-request assets/design-request-example.json

Existing generator defaults are preserved without a design request. The optional logo_file path is interpreted relative to the current working directory (or as an explicit absolute local path); only authorized assets should be used. Embed permitted assets at generation time. The generated workbook does not depend on the asset remaining available. A supplied logo must be inspected in the target client, especially in right-to-left sheets. No automatic website verification/download is implemented inside the builder.

Tests:

    python -m unittest discover -s tests -p test_layout_engine.py -v

Check card positions, merges, formula addresses, navigation, dropdown, literal header text, embedded image bytes and actual chart XML. These structural tests do not certify visual layout, correct Excel font rendering, chart resizing, live interaction, or printing. P01-D must create representative real XLSX prototypes in both languages and record visual and functional acceptance. No version bump.

فارسی: سربرگ و لوگو باید فشرده، کارت‌ها به تعداد نیاز و فاصله‌ها منظم باشند. لوگوی واقعی مجاز داخل فایل جاسازی می‌شود. فیلتر و لینک باید واقعی باشند. گزارش ساده بدون داشبورد اضافی ساخته شود. در نمونه تولید، کنترل دوره و هدف در گزارش تفصیلی حفظ شده و لینک داشبورد به آن متصل است. هنوز چاپ، ظاهر واقعی فارسی و انگلیسی و رفتار لوگو در اکسل دسکتاپ و موبایل تأیید نشده‌اند.
