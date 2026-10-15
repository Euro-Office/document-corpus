#!/usr/bin/env bash
# Usage: check-filenames.sh [path...]   (defaults to tracked files in bugs/, features/, samples/)
set -euo pipefail

kebab='[a-z0-9]+(-[a-z0-9]+)*'
ext='\.[a-z0-9]+(-README\.md)?'
bug_re="^bugs/${kebab}-[0-9]+-${kebab}${ext}\$"
other_re="^(features|samples)/${kebab}${ext}\$"

[ $# -eq 0 ] && set -- $(git ls-files bugs features samples)

status=0
for f in "$@"; do
	if [[ ! $f =~ $bug_re && ! $f =~ $other_re ]]; then
		echo "::error file=$f::Invalid name, see README.md#layout"
		status=1
	elif [[ $f == *-README.md && ! -e ${f%-README.md} ]]; then
		echo "::error file=$f::Sidecar without matching file ${f%-README.md}"
		status=1
	fi
done
exit $status
