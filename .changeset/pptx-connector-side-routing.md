---
'@betteroffice/pptx': minor
'@betteroffice/pptx-native': minor
'@betteroffice/pptx-react': patch
'@betteroffice/python-pptx': minor
'@betteroffice/rust-crates': minor
---

Adds `ConnectorSide` and optional `fromSide`, `toSide`, `detour`, and `adjustValues` fields on `LineDraft` (and `add_line` in Python) for orthogonal `bentConnector2..5` and `curvedConnector2` routing. Elbow connectors infer attachment sides from adjacent boxes by default; explicit options override inference.
