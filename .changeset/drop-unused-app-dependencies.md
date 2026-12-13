---
"@betteroffice/docs": patch
"@betteroffice/web": patch
"@betteroffice/demo": patch
---

Drop `motion`, `radix-ui` and `cnfast`, which no source file imports, and delete the unused `apps/docs/lib/cn.ts` re-export. `@radix-ui/react-select` stays.
