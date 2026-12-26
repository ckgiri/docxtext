# Security

docxtext has no dependencies and makes no network requests. It does not load external entities, and it does not expand entities that a document defines.

Files can be made to unpack to a huge size. docxtext stops at `maxSize`, which is 100 MB by default. Choose a lower limit for files from strangers.

The text can contain anything the author wrote, including HTML. Escape it before you put it into a page.

Please report vulnerabilities through [GitHub's private vulnerability reporting](https://github.com/ckgiri/docxtext/security/advisories/new), and not in a public issue.
