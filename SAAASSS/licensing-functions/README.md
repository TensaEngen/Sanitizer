# Grid Extractor Licensing API (Azure Functions, Java)

This is a separate Azure Functions v4 Java module. It does not replace the Spring Boot SaaS project or the desktop app. It is an initial test-mode backend for Paystack checkout, callback verification, webhook verification, and license-check API scaffolding.

## Endpoints

- `GET /api/health` — public health probe.
- `POST /api/payments/initialize` — accepts `{ "email": "buyer@example.com", "customerName": "Organization", "deviceId": "stable-install-id" }`, creates a Paystack transaction on the server, and returns the hosted checkout URL.
- `GET /api/payments/callback?reference=...` — server-verifies the reference and displays a status. The browser callback does **not** grant a license.
- `POST /api/payments/webhook` — validates `x-paystack-signature` using HMAC-SHA512, then verifies the transaction with Paystack before fulfilling a license.
- `POST /api/licenses/check` — test scaffold for device license refresh.

## Paystack test dashboard setup

1. Use Paystack test mode and obtain the test secret key from its dashboard.
2. Deploy this Functions app first so it has a public HTTPS host.
3. Set the test callback URL to `https://<host>/api/payments/callback` (also passed during transaction initialization).
4. Set the test webhook URL to `https://<host>/api/payments/webhook`.
5. Test checkout and check Azure Functions logs plus Paystack test webhook delivery logs.

The callback URL is for the user's browser experience only. Fulfillment happens only after the signed webhook is verified and the transaction is independently verified through Paystack's Verify Transaction API.

## Local setup

Copy `local.settings.json.example` to `local.settings.json` and set local test values. Do not commit that file, and never use live secrets locally. `LICENSE_MONTHLY_AMOUNT_MINOR` uses the smallest currency unit. Example values are placeholders; confirm your intended NGN price and plan with your Paystack account settings.

Install Azure Functions Core Tools v4, Azure Functions runtime prerequisites, and Maven. From this directory:

- `mvn clean package`
- `mvn azure-functions:run`

For Azure deployment, replace `REPLACE_WITH_RESOURCE_GROUP` and `REPLACE_WITH_AZURE_REGION` in `pom.xml`, configure every secret as Function App application settings (prefer Azure Key Vault references), then deploy with `mvn azure-functions:deploy`.

## Critical production work remaining

This starter is **not production-ready**. In-memory license, checkout, and idempotency maps are lost on cold start/scale-out. Use persistent Azure SQL/Cosmos DB/Table Storage with unique transaction-reference constraints and atomic state transitions. Add authentication/rate limiting to activation and license-check endpoints, device replacement/revocation workflows, verified subscription renewal/cancellation/refund handling, and audit logging. Define privacy retention/deletion before collecting customer identifiers.

The sample `signLicense` currently uses HMAC and an environment secret. That is not appropriate for validating licenses in a distributed desktop client, because a verifier secret embedded in the client can be extracted. Replace with an asymmetric signing design: private signing key only in server-side Key Vault; public verification key shipped with the app. Implement and test the desktop verifier, expiry rules, and seven-day offline grace before issuing licenses.
