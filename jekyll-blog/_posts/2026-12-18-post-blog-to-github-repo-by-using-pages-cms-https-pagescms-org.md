---
title: Post blog to GitHub repo by using Pages CMS https://pagescms.org
date: 2026-12-18
author: Charlih Chen
description: >-
  Q: For jekyll blog posting, is there another way; like the web GUI to write
  blog instead of just create new file on /jekyll-blog/_posts/?

  A:

  Yes, the best fit for your setup is Pages CMS: a free, open-source web GUI
  that sits on top of your GitHub repo. By using it to post blog on GitHub page.

  ---

  ![pagescms.org pricing](/jekyll-blog/assets/images/pagescms.jpg)
categories:
  - Blog tool
  - Post
tags:
  - blog tool
  - post
image: https://hatmt.com/images/app.pagescms.org-sign-in.webp
layout: post
---
Q: For jekyll blog posting, is there another way; like the web GUI to write blog instead of just create new file on /jekyll-blog/\_posts/?

A:

Yes, the best fit for your setup is Pages CMS: a free, open-source web GUI that sits on top of your GitHub repo. By using it to post blog on GitHub page.

Jekyll site uses the follolwing structure to keep assets organized:

\~\~\~

├── assets  
│   ├── css  
│   ├── images &lt;= jekyll-blog/assets/images  
│   └── js

\~\~\~

...

e.g.

repo\_root/jekyll-blog/assets/images/pagescms.jpg

---

!\[["pagescms](http://pagescms.org) pricing"\](jekyll-blog/assets/images/pagescms.jpg)