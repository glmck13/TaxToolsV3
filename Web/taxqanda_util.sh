#!/usr/bin/env bash

[ "$REDIRECT" = "true" ] && exit

. ~www-data/cgi/m365.cgi

export DOCUMENT_ROOT="/var/www/tarrantadvisors"
export SP_MOUNT_ROOT="/var/www/SharePoint/Company"
export SP_SITE_URL="https://tarrantadvisors.sharepoint.com/sites/Company"

${0%.*}.py "$@"
