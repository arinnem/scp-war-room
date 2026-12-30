# Run the SCP pages on a Linux VM (port 8080)

The site is plain HTML, CSS and JavaScript. The VM only hands out files: there is no database, no build step and no Node.js or Python to keep running. The data stays in Google Sheets and updates still go through the Apps Script web app, straight from each person's browser unless the container's [Google relay](#google-relay-off-by-default) is on.

There are two ways to run it. Use one of them on a VM, not both, because both use port 8080:

- **Container, updated by a pipeline:** see the next section.
- **nginx installed directly with `install.sh`:** see everything after it.

## Container

`Dockerfile` runs the tests, then packs only the web pages with nginx. A failing test stops the build.

A pipeline builds the image, pushes it to a registry, and runs `deploy/docker/vm-update.sh <tag>` on the VM with these settings:

| Name | Meaning |
| --- | --- |
| `APP_NAME` | Container name |
| `DEPLOY_DIR` | Folder on the VM for this app's `docker-compose.yml` and `.env` |
| `HOST_PORT` | 8080 |
| `IMAGE` | Image name without the tag |

The script stops before changing anything if another program holds the port. After starting the new version it checks `GET /api/health`, which returns the running version, and goes back to the previous version if that fails. `GET /` also answers `200` for a health check.

The pages answer both at `/` and under `/tien-do-scp/`, so a shared host name can forward `/tien-do-scp` to this port without rewriting the path.

The pipeline definition is kept in the company's own repository, not here, because this repository is public. The container itself speaks plain HTTP, so put it behind the company's HTTPS proxy before sending people the address.

To try it on any computer with Docker: `docker build -t scp-war-room . && docker run --rm -p 8080:8080 scp-war-room`

### Google relay (off by default)

Normally each person's browser reads the Google Sheet and calls the Apps Script web app itself. Where the network blocks Google for people but not for the VM, the container can do it for them, so browsers only contact the site's own address. Get the network owner's agreement first, because this goes around that block.

Set both of these for `vm-update.sh` (or `docker run -e`). With neither, nothing changes; with only one, the container refuses to start.

| Name | Meaning |
| --- | --- |
| `GOOGLE_SHEET_ID` | ID of the Public Sheet, the same one as in `?sheet=` |
| `GOOGLE_WEBAPP_ID` | The part between `/s/` and `/exec` in the web app address |

The relay only reads the `P_...` tabs of that one Sheet and only posts to that one web app. It checks Google's certificates, and drops cookies in both directions. If the web app gets a new address, change `GOOGLE_WEBAPP_ID` and deploy again, otherwise codes and updates stop working. Links that open a Google page, such as the Sheet itself or an Apps Script form, are not relayed.

## What you need

| Where | Needed |
| --- | --- |
| VM | Debian/Ubuntu or RHEL/Rocky/Alma with systemd, `sudo`, and `git`. The script installs `nginx` and `curl`. 1 vCPU, 1 GB RAM and 1 GB of free disk are plenty. |
| Network to the VM | TCP 8080 open from your users to the VM, in the cloud security group or company firewall as well as on the VM. |
| VM to the internet | Only for installing packages and `git pull` from github.com. |
| Each user's browser | Must reach `docs.google.com`, `script.google.com` and `script.googleusercontent.com`. The Báo cáo page also loads fonts from `fonts.googleapis.com` and `fonts.gstatic.com`. |

## Install

```bash
sudo apt-get update && sudo apt-get install -y git      # RHEL family: sudo dnf install -y git
sudo git clone https://github.com/arinnem/scp-war-room.git /opt/scp-war-room
cd /opt/scp-war-room
sudo ./deploy/install.sh
```

The script installs nginx, copies only the web pages to `/var/www/scp-war-room`, serves them on port 8080, opens the port in `ufw` or `firewalld` if one is active, and checks that every page answers. nginx starts again by itself after a reboot.

Then open this from another computer:

```
http://<VM name or IP>:8080/dashboard/?sheet=<PUBLIC_SHEET_ID>
```

`<PUBLIC_SHEET_ID>` is the ID in today's dashboard address. Without `?sheet=` the page shows sample data.

If the page opens on the VM (`curl -I http://127.0.0.1:8080/dashboard/`) but not from another computer, the port is still closed in the cloud security group or company firewall.

For a health check, use `GET /` on port 8080: it answers `200` while the site is up. There is no backend, so no other port is needed.

## Turn on HTTPS

Do this before you send the new address to people. Reasons:

- Apps Script only accepts `https://` addresses for the links it puts in emails.
- The "Chép link Bookmark tự đồng bộ" button only works on HTTPS.
- On plain HTTP, someone on the network could alter the page and capture the codes people type.

You need a host name for the VM and a certificate for that name, usually from the IT team. The port stays 8080.

```bash
sudo TLS_CERT=/etc/ssl/scp/fullchain.pem TLS_KEY=/etc/ssl/scp/key.pem ./deploy/install.sh
```

After that the address is `https://<host name>:8080/...`, and `http://` on that port stops working. After renewing the certificate in the same place, run `sudo systemctl reload nginx`.

If the company already has an HTTPS proxy, leave the VM on HTTP and point the proxy at `http://<VM>:8080`. Allow port 8080 from the proxy only.

## Move people to the new address

1. In the main Google Sheet, tab `CauHinh`, set:
   - `DASHBOARD_URL` to `https://<host name>:8080/dashboard/?sheet=<PUBLIC_SHEET_ID>`
   - `GANTT_URL` to `https://<host name>:8080/gantt/?sheet=<PUBLIC_SHEET_ID>`
2. Run `setup` in Apps Script so the form descriptions carry the new link. No new web app deployment is needed.
3. Keep GitHub Pages on for now. Links in emails already sent, and drafts already in `HopThuOutlook`, still point there.

Until you have HTTPS, leave both values as they are. With an `http://` address, emails lose the dashboard link and personal links fall back to the old web app page.

Browsers remember codes per address, so everyone enters their tiểu ban code once more on the new one. Admin bookmarks with `#key=` must be made again.

## Update to a new version

```bash
cd /opt/scp-war-room
sudo git pull
sudo ./deploy/install.sh        # with the same PORT, TLS_CERT and TLS_KEY as before
```

Merging to `main` updates GitHub Pages by itself, but not the VM.

To go back: `sudo git checkout <older commit>`, run the script again, and later return with `sudo git checkout main`.

## Everyday commands

| Task | Command |
| --- | --- |
| Is it running? | `systemctl status nginx` |
| What is using port 8080? | `sudo ss -ltnp 'sport = :8080'` |
| Errors | `sudo tail -50 /var/log/nginx/error.log` |
| Use another port | `sudo PORT=9000 ./deploy/install.sh` |

To remove the site: delete `/etc/nginx/conf.d/scp-war-room.conf` and `/var/www/scp-war-room`, then `sudo systemctl reload nginx`.

## Who can read the data

The code screen hides the pages, not the data. Anyone with the link to the Public Google Sheet can still read it, wherever the site is hosted. Moving to an internal VM does not change that.
