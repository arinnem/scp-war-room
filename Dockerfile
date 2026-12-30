# The SCP pages in a container. Nothing is installed from the internet; only the two base images are pulled.
# 1) test: a failing test stops the build, so it never reaches the VM
FROM node:22-alpine AS test
WORKDIR /app
ENV TZ=Asia/Ho_Chi_Minh
COPY . .
RUN npm test && touch /tests-passed

# 2) what runs: nginx with the web pages only (never apps-script, docs, tests)
FROM nginx:alpine
COPY --from=test /tests-passed /tests-passed
COPY deploy/docker/nginx.conf /etc/nginx/conf.d/default.conf
COPY index.html /srv/www/
COPY dashboard /srv/www/dashboard
COPY gantt /srv/www/gantt
COPY report /srv/www/report
COPY dtxd-flow /srv/www/dtxd-flow
# Same pages under /tien-do-scp/, for a proxy that forwards that path without removing it
RUN ln -s . /srv/www/tien-do-scp
# Google relay: off unless GOOGLE_SHEET_ID and GOOGLE_WEBAPP_ID are set when the container starts
COPY deploy/docker/google-relay.conf /etc/nginx/google-relay.conf
COPY deploy/docker/google-relay.sh /docker-entrypoint.d/40-google-relay.sh
RUN mkdir -p /etc/nginx/relay && chmod 755 /docker-entrypoint.d/40-google-relay.sh
ARG APP_VERSION=dev
RUN chmod -R u=rwX,go=rX /srv/www && mkdir -p /srv/health && printf '{"ok":true,"version":"%s"}\n' "$APP_VERSION" > /srv/health/health.json
EXPOSE 8080
HEALTHCHECK --interval=30s --timeout=5s --start-period=5s --retries=3 CMD wget -q --spider http://127.0.0.1:8080/api/health || exit 1
