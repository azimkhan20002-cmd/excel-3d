FROM nginx:1.27-alpine

ENV PORT=8080

COPY nginx.conf.template /etc/nginx/templates/default.conf.template
COPY index.html styles.css formulaEngine.js presets.js renderer3d.js app.js /usr/share/nginx/html/

EXPOSE 8080
