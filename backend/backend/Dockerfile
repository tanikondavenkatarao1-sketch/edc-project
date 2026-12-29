FROM node:20-alpine

WORKDIR /app
RUN apk add --no-cache postgresql-client
COPY package.json package-lock.json* ./
RUN npm install --omit=dev
COPY . .
RUN mkdir -p /app/uploads
COPY startup.sh /app/startup.sh
RUN chmod +x /app/startup.sh

EXPOSE 5000
CMD ["/app/startup.sh"]
