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
Q: For jekyll blog posting, is there another way; like the web GUI to write blog instead of just create new file on /jekyll-blog/_posts/?

A:
Yes, the best fit for your setup is Pages CMS: a free, open-source web GUI that sits on top of your GitHub repo. By using it to post blog on GitHub page.

Jekyll site uses the follolwing structure to keep assets organized:

```
.
├── _posts
│   ├── 2026-12-18-my-post.md <== ![Alt text]({{ site.baseurl }}/assets/images/pagescms.jpg)
├── assets  
│   ├── css  
│   ├── images <== jekyll-blog/assets/images
|   ├── └──pagescms.jpg
│   └── js
...
```
e.g.

repo_root/jekyll-blog/assets/images/pagescms.jpg

Q: How to using image paths in Jekyll MD file for GitHub Page?
A:
![Alt text]({{ site.baseurl }}/assets/images/pagescms.jpg)

---

!["pagescms pricing"](/assets/images/pagescms.jpg)

```
![Alt text]({{ site.baseurl }}/assets/images/pagescms.jpg) <== OK
vs.
!["pagescms pricing"](/assets/images/pagescms.jpg) <== Not OK
```
