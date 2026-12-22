#!/usr/bin/env bash
###############################################################################
#
# set-version.sh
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

# Sets the version in VERSION, package.json and package-lock.json, e.g. set-version.sh 0.8.1
# Used by the release workflow; needs npm. Run it from the project folder.

set -euo pipefail

version="${1:-}"
if ! echo "$version" | grep -qE '^[0-9]+\.[0-9]+\.[0-9]+(-[a-zA-Z0-9.]+)?$'; then
    echo ".: ERROR: Invalid version '$version'. Expected: major.minor.patch (e.g. 0.8.1)" >&2
    exit 1
fi

number="${version%%-*}"
qualifier=""
case "$version" in *-*) qualifier="${version#*-}" ;; esac

{
    echo "major.number        = $(echo "$number" | cut -d. -f1)"
    echo "minor.number        = $(echo "$number" | cut -d. -f2)"
    echo "revision.number     = $(echo "$number" | cut -d. -f3)"
    echo "qualifier           =${qualifier:+ $qualifier}"
} > VERSION

# also updates package-lock.json; the same version again is no error
npm version "$version" --no-git-tag-version --allow-same-version >/dev/null
echo ".: Version set to $version"
