# BetterOffice PDF

`betteroffice-ooxml-pdf` defines a format-neutral PDF writer API for BetterOffice engines.
Its page model describes drawing operations in painter's order.
Coordinates are in PDF points, with the origin at the top left and y increasing downward.

Documents register shared fonts and images once and reference them by ID.
Pages carry paths, glyph runs, images, and links.

The writer produces deterministic PDFs with filled and stroked paths, clipping, transforms,
solid colors with alpha, and transparency groups. It supports budgets for output size and
writer memory. Text, images, links, and gradients will follow.
