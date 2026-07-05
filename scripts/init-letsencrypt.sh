#!/usr/bin/env bash
# One-time bootstrap: get the first Let's Encrypt certificate.
# Run this BEFORE starting the nginx/prod stack - nginx will fail to
# start if the cert files it's configured to read don't exist yet.
#
# Usage: ./scripts/init-letsencrypt.sh yourdomain.com you@example.com

set -euo pipefail

DOMAIN="${1:?Usage: $0 <domain> <email>}"
EMAIL="${2:?Usage: $0 <domain> <email>}"

cd "$(dirname "$0")/.."

mkdir -p certbot/conf certbot/www

echo "Requesting certificate for ${DOMAIN} (make sure its DNS A record already points at this server)..."

docker run --rm \
  -p 80:80 \
  -v "$(pwd)/certbot/conf:/etc/letsencrypt" \
  -v "$(pwd)/certbot/www:/var/www/certbot" \
  certbot/certbot certonly --standalone \
  -d "${DOMAIN}" \
  --email "${EMAIL}" \
  --agree-tos --no-eff-email

echo
echo "Done. Now edit nginx/conf.d/guardrail.conf and replace YOUR_DOMAIN_HERE with ${DOMAIN},"
echo "then run: docker compose -f docker-compose.prod.yml up -d"
