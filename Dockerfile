FROM node:18-alpine

WORKDIR /app

COPY package.json ./
RUN npm install --production

COPY manifest.xml generate-icons.js ./
COPY src/ ./src/
COPY assets/ ./assets/

EXPOSE 3000

CMD ["npx", "http-server", ".", "-p", "3000", "-S", "-C", "/certs/cert.pem", "-K", "/certs/key.pem", "--cors", "-a", "0.0.0.0"]
