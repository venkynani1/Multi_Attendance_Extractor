# Hosting on Cloudflare Pages (Free plan)

The app is a set of static files. There is no server, database, API key or environment variable.

**Before you roll it out:** open the finished `pages.dev` address on one of the laptops that can't open Vercel. Some companies block `pages.dev` as well. If yours does, ask IT to allow your exact address, `https://<project>.pages.dev`.

**Current addresses.** Both serve the same files from `cloudflare-free-optimized` and update on every push:

- Main: <https://multi-attendance-extractor.ctadel.workers.dev> (Cloudflare Workers, configured by `wrangler.jsonc`)
- Earlier: <https://multi-attendance-extractor.pages.dev> (Cloudflare Pages)

On Workers, change build settings under the Worker's **Settings > Builds**, and roll back from its **Deployments** tab. Static files are free and unlimited there too. Sections 1 to 5 below describe the Pages project.

## 1. Connect GitHub and deploy

1. Sign in at <https://dash.cloudflare.com> (a free account is enough).
2. Open **Workers & Pages** and select **Create application** if you're asked.
3. At the bottom of the page, choose the link that continues to **Pages** (**Get started** or **Continue to Pages**). Don't use the Workers option above it.
4. Choose **Import an existing Git repository**, then **GitHub**.
5. GitHub asks which repositories Cloudflare may use. Choose **Only select repositories** and pick `Multi_Attendance_Extractor`.
6. Select the repository, then **Begin setup**, and enter:

| Setting | Value |
| --- | --- |
| Project name | Your choice. It becomes `https://<project name>.pages.dev` |
| Production branch | `cloudflare-free-optimized` |
| Framework preset | Vue (or None) |
| Build command | `npm run build` |
| Build output directory | `dist` |
| Root directory | leave empty |
| Environment variables | none |

7. Select **Save and Deploy**. The site becomes public when the build ends.

`.node-version` selects Node 22. `public/_headers` sets security headers and caching, and `public/404.html` handles unknown addresses. All are picked up automatically.

## 2. Automatic deployment after updates

Every push to the production branch builds and publishes the site. A failed build leaves the current site in place.

```sh
git checkout cloudflare-free-optimized
npm ci && npm test && npm run build
git commit -am "Describe the change"
git push
```

Cloudflare also builds a public preview for every other branch, `main` included. To stop that: **Settings > Build > Branch control > Preview branch > None**.

If you later merge this branch into `main`, change **Production branch** in the same place.

## 3. Without GitHub: upload the ZIP

In step 4 choose **Drag and drop your files** instead, name the project, add the `dist` ZIP and select **Deploy site**. For each update, open the project and select **Create a new deployment**. You can't switch a project between this and GitHub later; you would create a new project.

## 4. Check the live site

1. Extract and export a small attendance file.
2. Press **F12 > Network** and do it again. Only files from your own address should be listed, all `GET`, with nothing sent.
3. Leave **Web Analytics** off for the project. The security headers would block its script anyway.

## 5. Rolling back

- **A bad Cloudflare release:** project > **Deployments** > an earlier successful one > **...** > **Rollback to this deployment**. Then revert the commit, or the next push publishes it again.
- **Leave Cloudflare entirely:** keep using the Vercel address. `main` and the Vercel project were not changed.
- **Remove the Cloudflare site:** project > **Settings** > **Delete project**.

## 6. Cost and limits

Expected cost: **₹0 a month**. Limits of the Free plan when this was written (December 2026):

| Limit | Free plan | This app |
| --- | --- | --- |
| Requests for static files | Free and unlimited | All requests are static files |
| Builds | 500 a month, one at a time | One for each push |
| Files on a site | 20,000 | About 10 |
| Size of one file | 25 MiB | Under 1 MB |

A custom domain is optional and is the only thing here you could pay for. Current limits: <https://developers.cloudflare.com/pages/platform/limits/>

## 7. What still mentions Vercel or Azure

- **Vercel:** only `vercel.json`. The app and the Cloudflare build don't use it. On this branch it tells Vercel not to build `cloudflare-free-optimized`, while `main` keeps deploying as before. Delete it once you've retired the Vercel project.
- **Azure:** nothing. The unused `azure-webapps-node.yml` template was removed on this branch. It still exists on `main`.
