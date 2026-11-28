# Gmail add-on: dev build calls APIs that don't exist

Covers the API Gateway ids in `env.gs` (`ENVIRONMENTS.dev`) and how to check
them. Fixed in v 2.5.20.

## Symptom
In the **dev** add-on ("Cybernut Dev"), reporting an email fails or picks the
wrong region:

- Region lookup fails in every region. The logs show `/userregion` answering
  `{"message":"Not Found"}` (that is API Gateway's own 404, not our Lambda).
- For ap-southeast-1 and eu-central-1 domains, the domain check
  (`/admindomainsgoogle`), `/campaignversion` and report sending
  (`/eventdispatcher`) also fail: a 404, or no connection at all.

Prod is not affected.

## Root cause
The dev ids were copied from the old `dev` branch when `env.gs` was created
(commit 68d8f9e). Several of those APIs had since been deleted or rebuilt in
AWS, and others pointed at the wrong stack:

| Field | Old id | Problem | Correct id (stack) |
| --- | --- | --- | --- |
| `userRegionHost` | `rg0w8yelb6` | admin-api-stack-d, no `/userregion` route | `u2o82lbd9f` (global-stack-d-api) |
| ap-southeast-1 `verifyUrl` | `9tp2t9h2o2` | geo-location-d, only `/geolocation` | `k8ybd3tzk1` (global-stack-d-api) |
| eu-central-1 `verifyUrl` | `9v7i6h5197` | geo-location-d, only `/geolocation` | `5nby1sjcpf` (global-stack-d-api) |
| ap-southeast-1 `serviceUrl` | `cllxz8kqk7` | API deleted | `7p7dh93qzj` (reported-threats-d-api) |
| eu-central-1 `serviceUrl` | `7jww0knq3g` | API deleted | `cfr8mmmw61` (reported-threats-d-api) |

Nothing checked the ids against AWS, and dev is used far less than prod, so
nobody noticed.

## Which stack serves what
Use this when an id needs replacing again. Names are the dev stacks; test
uses `-t-`, prod uses its own account.

| `env.gs` field | Routes the add-on calls | Stack |
| --- | --- | --- |
| `userRegionHost` (us-east-1 only) | `GET /userregion` | `global-stack-d-api` |
| `verifyUrl` | `GET /admindomainsgoogle`, `POST /campaignversion` | `global-stack-d-api` |
| `telemetryHost` (us-east-1 only) | `POST /microsoftaddinactivitynew` | `reported-threats-d-api` |
| `serviceUrl` | `POST /eventdispatcher` | `reported-threats-d-api` |

## How to fix
1. Find the API id for the stack in each region (dev AWS account):
   ```sh
   for r in us-east-1 ap-southeast-1 eu-central-1; do
     echo "== $r"
     aws apigatewayv2 get-apis --region $r \
       --query "Items[?contains(Name,'global-stack-d') || contains(Name,'reported-threats-d')].[ApiId,Name]" \
       --output text
   done
   ```
2. Confirm the id has the route:
   ```sh
   aws apigatewayv2 get-routes --region ap-southeast-1 --api-id k8ybd3tzk1 \
     --query 'Items[].RouteKey' --output text
   ```
3. Update `ENVIRONMENTS.dev` in `env.gs` **and** the dev block of the
   `urlFetchWhitelist` in `Appscript.json` (the hand-paste template).
4. `npm test`, bump the version in `package.json`, open a PR. Merging to
   `dev` deploys the dev project.

## How to verify
- A wrong id answers with API Gateway's own `{"message":"Not Found"}`, or
  doesn't resolve. A correct id reaches the Lambda:
  ```sh
  curl -s "https://u2o82lbd9f.execute-api.us-east-1.amazonaws.com/userregion?domain=example.com"
  # {"message":"AWS region not found for domain"}   <- Lambda answered: right API
  curl -s "https://k8ybd3tzk1.execute-api.ap-southeast-1.amazonaws.com/admindomainsgoogle" -o /dev/null -w "%{http_code}\n"
  # 400 (missing params)                           <- right API; 404 means wrong API
  ```
- In the dev add-on, run `debugEnvironment()` from the editor and check the
  logged hosts, then report a test email from an account in each region.

## Same ids elsewhere
`cybernut-phishing-ext/config.js` still has the old dev ids `9v7i6h5197`,
`cllxz8kqk7` and `7jww0knq3g`, and `cybernut-outlook-addon`'s built
`dist/taskpane.js` has `9tp2t9h2o2`, `9v7i6h5197`, `cllxz8kqk7` and
`7jww0knq3g`. Check those projects the same way.
