#!/usr/bin/env bash
# Runs ON the Oracle VM (Canonical Ubuntu 22.04/24.04, user "ubuntu" with sudo).
# deploy.sh uploads the code and the three secret files to /tmp first.
# Safe to run again on every deploy: data/ (the small database) is never touched.
set -euo pipefail

APP_DIR=/opt/payment_bot
APP_USER=paymentbot

echo "==> System packages"
sudo apt-get update -qq
sudo DEBIAN_FRONTEND=noninteractive apt-get install -y -qq python3 python3-venv tzdata >/dev/null

echo "==> Swap (the free AMD server has only 1 GB of memory)"
if ! swapon --show | grep -q .; then
    sudo fallocate -l 1G /swapfile
    sudo chmod 600 /swapfile
    sudo mkswap /swapfile >/dev/null
    sudo swapon /swapfile
    echo '/swapfile none swap sw 0 0' | sudo tee -a /etc/fstab >/dev/null
fi

echo "==> Service user and files"
id -u "$APP_USER" >/dev/null 2>&1 || sudo useradd --system --create-home --shell /usr/sbin/nologin "$APP_USER"
sudo mkdir -p "$APP_DIR/data"
sudo tar -xf /tmp/payment_bot.tar -C "$APP_DIR"
sudo install -m 600 /tmp/payment_bot.env "$APP_DIR/.env"
sudo install -m 600 /tmp/payment_bot_service_account.json "$APP_DIR/service_account.json"
sudo install -m 600 /tmp/payment_bot_suppliers.xlsx "$APP_DIR/suppliers.xlsx"
rm -f /tmp/payment_bot.tar /tmp/payment_bot.env /tmp/payment_bot_service_account.json /tmp/payment_bot_suppliers.xlsx
sudo chown -R "$APP_USER": "$APP_DIR"

echo "==> Python packages"
sudo -u "$APP_USER" python3 -m venv "$APP_DIR/.venv"
sudo -u "$APP_USER" "$APP_DIR/.venv/bin/pip" install -q --upgrade pip
sudo -u "$APP_USER" "$APP_DIR/.venv/bin/pip" install -q -r "$APP_DIR/requirements.txt"

echo "==> systemd service (starts on boot, restarts if it crashes)"
sudo cp "$APP_DIR/deploy/payment-bot.service" /etc/systemd/system/payment-bot.service
sudo systemctl daemon-reload
sudo systemctl enable payment-bot >/dev/null 2>&1
sudo systemctl restart payment-bot
sleep 15
sudo systemctl --no-pager status payment-bot | head -n 5
echo "==> Last log lines"
sudo journalctl -u payment-bot -n 15 --no-pager -o cat
