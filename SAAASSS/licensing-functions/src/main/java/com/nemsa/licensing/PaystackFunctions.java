package com.nemsa.licensing;

import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import com.fasterxml.jackson.databind.node.ObjectNode;
import com.microsoft.azure.functions.ExecutionContext;
import com.microsoft.azure.functions.HttpMethod;
import com.microsoft.azure.functions.HttpRequestMessage;
import com.microsoft.azure.functions.HttpResponseMessage;
import com.microsoft.azure.functions.HttpStatus;
import com.microsoft.azure.functions.annotation.AuthorizationLevel;
import com.microsoft.azure.functions.annotation.FunctionName;
import com.microsoft.azure.functions.annotation.HttpTrigger;

import javax.crypto.Mac;
import javax.crypto.spec.SecretKeySpec;
import java.io.IOException;
import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.nio.charset.StandardCharsets;
import java.security.MessageDigest;
import java.time.Instant;
import java.time.temporal.ChronoUnit;
import java.util.Base64;
import java.util.HexFormat;
import java.util.Map;
import java.util.UUID;
import java.util.concurrent.ConcurrentHashMap;

/** HTTP endpoints for Paystack checkout/webhooks and signed license validation.
 * Configure persistent storage before production; the in-memory maps are local/test only.
 */
public class PaystackFunctions {
    private static final ObjectMapper JSON = new ObjectMapper();
    private static final HttpClient HTTP = HttpClient.newHttpClient();
    private static final String PAYSTACK_BASE = "https://api.paystack.co";
    // Local test/dev placeholders only. Azure app settings should supply both secrets.
    private static final ConcurrentHashMap<String, LicenseRecord> LICENSES = new ConcurrentHashMap<>();
    private static final ConcurrentHashMap<String, String> CHECKOUTS = new ConcurrentHashMap<>();
    private static final ConcurrentHashMap<String, Boolean> PROCESSED_EVENTS = new ConcurrentHashMap<>();

    @FunctionName("health")
    public HttpResponseMessage health(@HttpTrigger(name = "req", methods = {HttpMethod.GET}, authLevel = AuthorizationLevel.ANONYMOUS, route = "health") HttpRequestMessage<Void> request,
                                      ExecutionContext context) {
        return request.createResponseBuilder(HttpStatus.OK).body(Map.of("status", "ready")).build();
    }

    @FunctionName("paystackInitialize")
    public HttpResponseMessage initialize(@HttpTrigger(name = "req", methods = {HttpMethod.POST}, authLevel = AuthorizationLevel.ANONYMOUS, route = "payments/initialize") HttpRequestMessage<String> request,
                                          ExecutionContext context) {
        try {
            String secret = requiredSetting("PAYSTACK_SECRET_KEY");
            String callback = requiredSetting("PAYSTACK_CALLBACK_URL");
            JsonNode input = JSON.readTree(request.getBody() == null ? "{}" : request.getBody());
            String email = text(input, "email");
            String customer = text(input, "customerName");
            String deviceId = text(input, "deviceId");
            if (!email.matches("^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$")) return json(request, HttpStatus.BAD_REQUEST, Map.of("error", "A valid email is required."));
            if (customer.isBlank() || deviceId.isBlank()) return json(request, HttpStatus.BAD_REQUEST, Map.of("error", "customerName and deviceId are required."));

            long amount = Long.parseLong(requiredSetting("LICENSE_MONTHLY_AMOUNT_MINOR"));
            String currency = setting("LICENSE_CURRENCY", "NGN");
            String reference = "nemsa-" + UUID.randomUUID();
            ObjectNode metadata = JSON.createObjectNode();
            metadata.put("customerName", customer);
            metadata.put("deviceId", deviceId);
            metadata.put("product", "grid-extractor-monthly");
            ObjectNode payload = JSON.createObjectNode();
            payload.put("email", email);
            payload.put("amount", amount);
            payload.put("currency", currency);
            payload.put("reference", reference);
            payload.put("callback_url", callback);
            payload.set("metadata", metadata);

            HttpRequest paystackRequest = HttpRequest.newBuilder(URI.create(PAYSTACK_BASE + "/transaction/initialize"))
                .header("Authorization", "Bearer " + secret)
                .header("Content-Type", "application/json")
                .POST(HttpRequest.BodyPublishers.ofString(JSON.writeValueAsString(payload)))
                .build();
            HttpResponse<String> response = HTTP.send(paystackRequest, HttpResponse.BodyHandlers.ofString());
            JsonNode result = JSON.readTree(response.body());
            if (response.statusCode() / 100 != 2 || !result.path("status").asBoolean(false)) {
                context.getLogger().warning("Paystack initialization failed; status=" + response.statusCode());
                return json(request, HttpStatus.BAD_GATEWAY, Map.of("error", "Could not initialize checkout."));
            }
            CHECKOUTS.put(reference, deviceId);
            return json(request, HttpStatus.OK, Map.of(
                "reference", reference,
                "authorizationUrl", result.path("data").path("authorization_url").asText(),
                "accessCode", result.path("data").path("access_code").asText()
            ));
        } catch (Exception ex) {
            context.getLogger().severe("Checkout initialization error: " + ex.getMessage());
            return json(request, HttpStatus.INTERNAL_SERVER_ERROR, Map.of("error", "Checkout initialization failed."));
        }
    }

    @FunctionName("paystackCallback")
    public HttpResponseMessage callback(@HttpTrigger(name = "req", methods = {HttpMethod.GET}, authLevel = AuthorizationLevel.ANONYMOUS, route = "payments/callback") HttpRequestMessage<String> request,
                                        ExecutionContext context) {
        String reference = request.getQueryParameters().get("reference");
        if (reference == null || reference.isBlank()) {
            return request.createResponseBuilder(HttpStatus.BAD_REQUEST).body("Missing payment reference. Return to the application and retry.").build();
        }
        try {
            JsonNode verified = verifyTransaction(reference);
            JsonNode data = verified.path("data");
            if (!verified.path("status").asBoolean(false) || !"success".equals(data.path("status").asText()) || !validAmountAndCurrency(data)) {
                return request.createResponseBuilder(HttpStatus.BAD_REQUEST).body("Payment is not verified. You may close this page and check the application.").build();
            }
            // Callback is only a user-facing status page. Webhook performs license fulfillment.
            return request.createResponseBuilder(HttpStatus.OK).body("Payment verified. Return to PDFGridExtractor; license activation will complete shortly.").build();
        } catch (Exception ex) {
            context.getLogger().warning("Callback verification failed for reference " + reference + ": " + ex.getMessage());
            return request.createResponseBuilder(HttpStatus.BAD_GATEWAY).body("Could not verify payment yet. Return to the app and retry shortly.").build();
        }
    }

    @FunctionName("paystackWebhook")
    public HttpResponseMessage webhook(@HttpTrigger(name = "req", methods = {HttpMethod.POST}, authLevel = AuthorizationLevel.ANONYMOUS, route = "payments/webhook") HttpRequestMessage<String> request,
                                       ExecutionContext context) {
        String rawBody = request.getBody() == null ? "" : request.getBody();
        String signature = request.getHeaders().get("x-paystack-signature");
        try {
            String expected = hmacSha512Hex(requiredSetting("PAYSTACK_SECRET_KEY"), rawBody);
            if (signature == null || !MessageDigest.isEqual(expected.getBytes(StandardCharsets.US_ASCII), signature.getBytes(StandardCharsets.US_ASCII))) {
                return request.createResponseBuilder(HttpStatus.UNAUTHORIZED).body("Invalid webhook signature").build();
            }
            JsonNode event = JSON.readTree(rawBody);
            if (!"charge.success".equals(event.path("event").asText())) return request.createResponseBuilder(HttpStatus.OK).body("Ignored").build();
            JsonNode data = event.path("data");
            String reference = data.path("reference").asText();
            if (reference.isBlank()) return request.createResponseBuilder(HttpStatus.BAD_REQUEST).body("Missing reference").build();
            String eventId = reference + ":" + data.path("id").asText();
            if (PROCESSED_EVENTS.putIfAbsent(eventId, true) != null) return request.createResponseBuilder(HttpStatus.OK).body("Already processed").build();

            JsonNode verified = verifyTransaction(reference);
            JsonNode verifiedData = verified.path("data");
            if (!verified.path("status").asBoolean(false) || !"success".equals(verifiedData.path("status").asText()) || !validAmountAndCurrency(verifiedData)) {
                PROCESSED_EVENTS.remove(eventId);
                return request.createResponseBuilder(HttpStatus.BAD_REQUEST).body("Transaction verification failed").build();
            }
            String deviceId = verifiedData.path("metadata").path("deviceId").asText(CHECKOUTS.getOrDefault(reference, ""));
            String customer = verifiedData.path("metadata").path("customerName").asText();
            String email = verifiedData.path("customer").path("email").asText();
            if (deviceId.isBlank() || customer.isBlank() || email.isBlank()) {
                PROCESSED_EVENTS.remove(eventId);
                return request.createResponseBuilder(HttpStatus.BAD_REQUEST).body("Checkout metadata is incomplete").build();
            }
            Instant expiry = Instant.now().plus(31, ChronoUnit.DAYS);
            LICENSES.put(deviceId, new LicenseRecord(customer, email, deviceId, expiry));
            return request.createResponseBuilder(HttpStatus.OK).body("License renewed").build();
        } catch (Exception ex) {
            context.getLogger().severe("Webhook handling failed: " + ex.getMessage());
            return request.createResponseBuilder(HttpStatus.INTERNAL_SERVER_ERROR).body("Webhook processing failed").build();
        }
    }

    @FunctionName("licenseCheck")
    public HttpResponseMessage licenseCheck(@HttpTrigger(name = "req", methods = {HttpMethod.POST}, authLevel = AuthorizationLevel.ANONYMOUS, route = "licenses/check") HttpRequestMessage<String> request,
                                             ExecutionContext context) {
        try {
            JsonNode input = JSON.readTree(request.getBody() == null ? "{}" : request.getBody());
            String deviceId = text(input, "deviceId");
            LicenseRecord license = LICENSES.get(deviceId);
            if (license == null || !license.expiresAt().isAfter(Instant.now())) return json(request, HttpStatus.FORBIDDEN, Map.of("active", false));
            return json(request, HttpStatus.OK, Map.of("active", true, "customerName", license.customerName(), "expiresAt", license.expiresAt().toString(), "licenseToken", signLicense(license)));
        } catch (Exception ex) {
            context.getLogger().severe("License check failed: " + ex.getMessage());
            return json(request, HttpStatus.INTERNAL_SERVER_ERROR, Map.of("error", "License check failed."));
        }
    }

    private JsonNode verifyTransaction(String reference) throws Exception {
        HttpRequest request = HttpRequest.newBuilder(URI.create(PAYSTACK_BASE + "/transaction/verify/" + reference))
            .header("Authorization", "Bearer " + requiredSetting("PAYSTACK_SECRET_KEY"))
            .GET().build();
        HttpResponse<String> response = HTTP.send(request, HttpResponse.BodyHandlers.ofString());
        if (response.statusCode() / 100 != 2) throw new IOException("Paystack verification returned " + response.statusCode());
        return JSON.readTree(response.body());
    }

    private boolean validAmountAndCurrency(JsonNode data) {
        try {
            return data.path("amount").asLong(-1) == Long.parseLong(requiredSetting("LICENSE_MONTHLY_AMOUNT_MINOR"))
                && setting("LICENSE_CURRENCY", "NGN").equals(data.path("currency").asText());
        } catch (NumberFormatException ex) {
            return false;
        }
    }

    private String signLicense(LicenseRecord license) throws Exception {
        String payload = license.customerName() + "|" + license.email() + "|" + license.deviceId() + "|" + license.expiresAt();
        String signature = hmacSha512Hex(requiredSetting("LICENSE_SIGNING_SECRET"), payload);
        return Base64.getUrlEncoder().withoutPadding().encodeToString(payload.getBytes(StandardCharsets.UTF_8)) + "." + signature;
    }

    private static String hmacSha512Hex(String secret, String body) throws Exception {
        Mac mac = Mac.getInstance("HmacSHA512");
        mac.init(new SecretKeySpec(secret.getBytes(StandardCharsets.UTF_8), "HmacSHA512"));
        return HexFormat.of().formatHex(mac.doFinal(body.getBytes(StandardCharsets.UTF_8)));
    }

    private static String requiredSetting(String name) {
        String value = System.getenv(name);
        if (value == null || value.isBlank()) throw new IllegalStateException("Missing application setting " + name);
        return value;
    }

    private static String setting(String name, String defaultValue) {
        String value = System.getenv(name);
        return value == null || value.isBlank() ? defaultValue : value;
    }

    private static String text(JsonNode node, String property) {
        return node.path(property).asText("").trim();
    }

    private static HttpResponseMessage json(HttpRequestMessage<?> request, HttpStatus status, Object body) {
        return request.createResponseBuilder(status).header("Content-Type", "application/json; charset=utf-8").body(body).build();
    }

    private record LicenseRecord(String customerName, String email, String deviceId, Instant expiresAt) { }
}
