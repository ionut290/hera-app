#!/usr/bin/env bash
# Staging-only, dedicated GitHub OIDC identity. No deploy and no credentials exported.
set -euo pipefail
project=varga-cantieri-v2-staging
number=394791335182
pool=cantieri-web-preview
provider=github
sa="cantieri-web-preview@$project.iam.gserviceaccount.com"
member="principalSet://iam.googleapis.com/projects/$number/locations/global/workloadIdentityPools/$pool/attribute.repository_id/1205177044"
condition="assertion.repository_id=='1205177044' && assertion.repository_owner_id=='148634773' && assertion.ref=='refs/heads/cantieri-web-001' && assertion.workflow_ref=='ionut290/hera-app/.github/workflows/cantieri-web-001-preview.yml@refs/heads/cantieri-web-001'"
test "$(gcloud projects describe "$project" --format='value(projectNumber)')" = "$number"
gcloud iam service-accounts describe "$sa" --project="$project" --format=json | jq -e --arg sa "$sa" '.email==$sa and (.disabled!=true)' >/dev/null
# Restrict and verify the provider before granting impersonation.
gcloud iam workload-identity-pools providers update-oidc "$provider" \
  --project="$project" --location=global --workload-identity-pool="$pool" \
  --issuer-uri=https://token.actions.githubusercontent.com \
  --attribute-mapping="google.subject=assertion.sub,attribute.repository_id=assertion.repository_id" \
  --attribute-condition="$condition" --no-disabled --quiet
gcloud iam workload-identity-pools providers describe "$provider" \
  --project="$project" --location=global --workload-identity-pool="$pool" --format=json | \
  jq -e --arg c "$condition" '.attributeCondition==$c and .oidc.issuerUri=="https://token.actions.githubusercontent.com" and .attributeMapping["google.subject"]=="assertion.sub" and .attributeMapping["attribute.repository_id"]=="assertion.repository_id" and (.disabled!=true) and ((.oidc.allowedAudiences // [])|length==0)' >/dev/null
# Scope impersonation to the dedicated service account and the exact repository.
gcloud iam service-accounts add-iam-policy-binding "$sa" --project="$project" \
  --role=roles/iam.workloadIdentityUser --member="$member" --condition=None --quiet >/dev/null
gcloud iam service-accounts get-iam-policy "$sa" --project="$project" --format=json | \
  jq -e --arg m "$member" 'any(.bindings[]; .role=="roles/iam.workloadIdentityUser" and (.members|index($m))!=null and .condition==null)' >/dev/null
echo CANTIERI_WEB_001_IDENTITY_OK
