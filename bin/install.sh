#!/usr/bin/env bash
###############################################################################
#
# install.sh
#
# Copyright by toolarium, all rights reserved.
#
# This file is part of the toolarium outlook-mcp.
#
# The outlook-mcp is free software: you can redistribute it and/or modify
# it under the terms of the GNU General Public License as published by
# the Free Software Foundation, either version 3 of the License, or
# (at your option) any later version.
#
# The outlook-mcp is distributed in the hope that it will be useful,
# but WITHOUT ANY WARRANTY; without even the implied warranty of
# MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See the
# GNU General Public License for more details.
#
# You should have received a copy of the GNU General Public License
# along with toolarium-outlook-mcp. If not, see <http://www.gnu.org/licenses/>.
#
###############################################################################

# Install from a checkout:   bin/install.sh [OPTION]...
# Install without a checkout: curl -fsSL https://raw.githubusercontent.com/toolarium/toolarium-outlook-mcp/master/bin/install.sh | bash
# Everything runs in main, so a download that breaks off runs nothing.

ARCHIVE_URL="${OUTLOOK_MCP_ARCHIVE_URL:-https://github.com/toolarium/toolarium-outlook-mcp/archive/refs/heads/master.tar.gz}"

# The path of a file with its symbolic links resolved; readlink -f is missing before macOS 12.3
resolve() {
    local file="$1" link
    while [ -L "$file" ]; do
        link="$(readlink "$file")"
        case "$link" in /*) file="$link" ;; *) file="$(dirname "$file")/$link" ;; esac
    done
    echo "$(cd "$(dirname "$file")" && pwd)/$(basename "$file")"
}

# Whether a browser that the server can use is installed
has_browser() {
    [ -n "${OUTLOOK_BROWSER:-}" ] && return 0
    local path
    for path in /opt/google/chrome/chrome /opt/microsoft/msedge/msedge /usr/bin/chromium \
        "/Applications/Microsoft Edge.app" "/Applications/Google Chrome.app"; do
        [ -e "$path" ] && return 0
    done
    return 1
}

help() {
    cat <<EOF
install.sh - Installs the Outlook MCP server. Can be repeated, e.g. after an update.

Started from a checkout, it installs that folder. Otherwise it downloads the project to
$HOME/.local/share/toolarium-outlook-mcp/app, or to OUTLOOK_MCP_HOME if set.
OUTLOOK_MCP_ARCHIVE_URL selects another archive, e.g. of a tag.

Overview of the available OPTIONs:
 -h, --help           Show this help message.
 --read-only          The assistant can only read, not prepare mails or calendar entries.
 --no-login           Do not sign in to Outlook.
 --no-register        Do not register the server with "claude mcp add", e.g. for another MCP client.
EOF
}

fail() {
    echo ".: ERROR: $1" >&2
    exit 1
}

# Downloads the project into $1, replacing an earlier download, never another folder.
download() {
    local target="$1" tmp
    command -v curl >/dev/null 2>&1 || fail "curl is required to download the project."
    if [ -e "$target" ] && ! grep -qs '"name": "toolarium-outlook-mcp"' "$target/package.json"; then
        fail "$target exists and is not toolarium-outlook-mcp. Remove it or set OUTLOOK_MCP_HOME to another folder."
    fi
    echo ".: Download toolarium-outlook-mcp to $target..."
    mkdir -p "$(dirname "$target")"
    tmp="$(mktemp -d "$(dirname "$target")/.download.XXXXXX")"
    if ! curl -fsSL "$ARCHIVE_URL" | tar -xz -C "$tmp" --strip-components=1; then
        rm -rf "$tmp"
        fail "The download from $ARCHIVE_URL failed."
    fi
    rm -rf "$target"
    mv "$tmp" "$target"
    chmod 755 "$target"
}

main() {
    local server_args=(serve --allow-drafts) login=true register=true source project server
    for arg in "$@"; do
        case "$arg" in
            -h|--help)     help; exit 0 ;;
            --read-only)   server_args=(serve) ;;
            --no-login)    login=false ;;
            --no-register) register=false ;;
            *)             fail "Unknown option $arg, see --help." ;;
        esac
    done

    # Take node from toolarium common-build if it is not in the path
    if ! command -v node >/dev/null 2>&1 && command -v cb >/dev/null 2>&1; then
        set +u; source "$(command -v cb)" --setenv >/dev/null 2>&1; set -u
    fi
    if ! command -v node >/dev/null 2>&1 || [ "$(node -p 'parseInt(process.versions.node, 10)')" -lt 20 ]; then
        fail "Node.js 20 or newer is required, see https://nodejs.org or run: source cb --setenv"
    fi

    source="${BASH_SOURCE[0]:-}"
    if [ -n "$source" ] && [ -f "$source" ] && [ -f "$(dirname "$(resolve "$source")")/../src/index.js" ]; then
        project="$(cd "$(dirname "$(resolve "$source")")/.." && pwd)"
    else
        project="${OUTLOOK_MCP_HOME:-$HOME/.local/share/toolarium-outlook-mcp/app}"
        download "$project"
    fi
    server="$project/bin/outlook-mcp"

    echo ".: Install dependencies..."
    (cd "$project" && npm ci --no-fund --no-audit)
    chmod +x "$server" "$project/bin/install.sh"

    if [ "$login" = true ]; then
        if ! has_browser; then
            fail "No browser found. Install Microsoft Edge or Google Chrome (on Linux also Chromium, not the snap package), or set OUTLOOK_BROWSER."
        fi
        echo ".: Sign in to Outlook..."
        "$server" login || echo ".: WARNING: Not signed in. Repeat it with: $server login" >&2
    fi

    if [ "$register" = true ]; then
        if ! command -v claude >/dev/null 2>&1; then
            fail "The command claude was not found. Install it and run: $project/bin/install.sh --no-login, or use --no-register for another MCP client."
        fi
        echo ".: Register the server with claude mcp add..."
        local current
        if current="$(claude mcp get outlook 2>/dev/null)"; then
            [[ "$current" == *outlook-mcp* ]] || fail "Another server named \"outlook\" is registered. Remove it first: claude mcp remove outlook"
            claude mcp remove outlook --scope user
        fi
        claude mcp add outlook --scope user -- "$server" "${server_args[@]}"
    fi

    echo ".: Done. Restart your MCP client and check that \"outlook\" is connected."
}

set -euo pipefail
main "$@"
