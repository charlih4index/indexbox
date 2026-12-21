---
title: Welcome to the indexbox.com blog
date: 2026-12-18
author: Charlih Chen
description: >-
  The indexbox.com blog now runs on Jekyll, inside the same site as the
  dictionaries.
categories:
  - indexbox
tags:
  - blog
  - jekyll
layout: post
---
The blog at [indexbox.com/blog/](https://indexbox.com/blog/) now runs on
[Jekyll](https://jekyllrb.com/), while the rest of indexbox.com — the
dictionaries, language tables, and index pages — stays on MyST.

New posts are plain Markdown files in `jekyll-blog/_posts/`, named
`YYYY-MM-DD-title.md`. Push to GitHub, and the deploy workflow builds both
sites and publishes them together.

Jekyll site uses the follolwing structure to keep assets organized:

```
.
├── assets  
│   ├── css  
│   ├── images &lt;= jekyll-blog/assets/images  
│   └── js
...
```

e.g.

repo_root/jekyll-blog/assets/images/pagescms.jpg