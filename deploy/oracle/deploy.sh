#!/usr/bin/env bash
# Deploy (or update) the bot on the Oracle VM from this computer. Run in Git Bash:
#     deploy/oracle/deploy.sh <server-public-ip> [path-to-ssh-private-key]
# Sends the code as it is on disk (files that git ignores are NOT sent), plus the three
# secret files that are kept out of git: .env, service_account.json, suppliers.xlsx.
set -euo pipefail

HOST=${1:?usage: deploy/oracle/deploy.sh <server-public-ip> [ssh-key]}
KEY=${2:-$HOME/.ssh/oracle_payment_bot}
SSH_USER=${SSH_USER:-ubuntu}

cd "$(dirname "$0")/../.."
for f in .env service_account.json suppliers.xlsx; do
    [ -f "$f" ] || { echo "Missing $f in $(pwd)" >&2; exit 1; }
done
[ -f "$KEY" ] || { echo "SSH key not found: $KEY" >&2; exit 1; }

ssh_cmd=(ssh -i "$KEY" -o StrictHostKeyChecking=accept-new -o ConnectTimeout=20 "$SSH_USER@$HOST")
send() { "${ssh_cmd[@]}" "umask 077 && cat > $2" < "$1"; }

echo "==> Uploading to $HOST"
git ls-files -c -o --exclude-standard | tar -cf - -T - | "${ssh_cmd[@]}" "cat > /tmp/payment_bot.tar"
send .env /tmp/payment_bot.env
send service_account.json /tmp/payment_bot_service_account.json
send suppliers.xlsx /tmp/payment_bot_suppliers.xlsx

"${ssh_cmd[@]}" "bash -s" < deploy/oracle/setup_server.sh

echo
echo "Done. Only one copy of the bot can run: stop it on this computer if it is still running."
echo "Logs:   ssh -i $KEY $SSH_USER@$HOST 'sudo journalctl -u payment-bot -f'"
