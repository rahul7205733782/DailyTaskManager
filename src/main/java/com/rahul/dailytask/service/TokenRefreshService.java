
package com.rahul.dailytask.service;

import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import com.rahul.dailytask.entity.WhatsAppBotMonitor;

import org.springframework.core.env.Environment;
import org.springframework.stereotype.Service;

import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.nio.charset.StandardCharsets;
import java.time.Duration;
import java.util.ArrayList;
import java.util.List;

@Service
public class TokenRefreshService {

    private final Environment environment;
    private final ObjectMapper objectMapper;
    private final HttpClient httpClient;

    public TokenRefreshService(
            Environment environment,
            ObjectMapper objectMapper) {

        this.environment = environment;
        this.objectMapper = objectMapper;

        this.httpClient = HttpClient.newBuilder()
                .connectTimeout(Duration.ofSeconds(15))
                .version(HttpClient.Version.HTTP_1_1)
                .build();
    }

    // =========================================
    // FETCH NEW TOKEN
    // =========================================
    public String fetchNewToken(WhatsAppBotMonitor client) {

        if (client == null || isBlank(client.getClientName())) {
            System.err.println("Token refresh skipped: client name missing");
            return null;
        }

        String clientName = client.getClientName().trim();

        System.out.println("======================================");
        System.out.println("TOKEN REFRESH STARTED: " + clientName);
        System.out.println("======================================");

        // Find matching client configuration
        String prefix = findClientPrefix(clientName);

        if (prefix == null) {
            System.err.println(
                    "No application.properties configuration found for: "
                            + clientName);
            return null;
        }

        // Read login configuration
        String authUrl = getProperty(prefix + ".auth-url");
        String email = getProperty(prefix + ".auth-email");
        String password = getProperty(prefix + ".auth-password");
        String basicAuth = getProperty(prefix + ".auth-basic");

        // Validate configuration
        if (isBlank(authUrl)
                || isBlank(email)
                || isBlank(password)
                || "CHANGE_ME".equalsIgnoreCase(password)) {

            System.err.println(
                    "Login configuration missing or invalid for: "
                            + clientName);
            return null;
        }

        try {

            // Validate URL
            URI loginUri = URI.create(authUrl);

            if (!"https".equalsIgnoreCase(loginUri.getScheme())
                    && !"http".equalsIgnoreCase(loginUri.getScheme())) {

                System.err.println("Invalid login URL scheme for " + clientName);
                return null;
            }

            System.out.println("Login endpoint host: " + loginUri.getHost());
            System.out.println("Login endpoint path: " + loginUri.getPath());
            System.out.println("Login HTTP method: POST");

            // Build JSON request body
            String requestBody = objectMapper.createObjectNode()
                    .put("email", email)
                    .put("password", password)
                    .toString();

            // Build HTTP request
            HttpRequest.Builder builder = HttpRequest.newBuilder()
                    .uri(loginUri)
                    .timeout(Duration.ofSeconds(30))
                    .header("Accept", "application/json")
                    .header("Content-Type", "application/json")
                    .header("User-Agent", "DailyTaskManager");

            // Optional Basic Authentication
            if (!isBlank(basicAuth)
                    && !"CHANGE_ME".equalsIgnoreCase(basicAuth)) {

                String value = basicAuth.trim();

                if (value.regionMatches(true, 0, "Basic ", 0, 6)) {
                    value = value.substring(6).trim();
                }

                builder.header("Authorization", "Basic " + value);
            }

            HttpRequest request = builder
                    .POST(HttpRequest.BodyPublishers.ofString(
                            requestBody,
                            StandardCharsets.UTF_8))
                    .build();

            System.out.println("Sending login request for: " + clientName);

            HttpResponse<String> response = httpClient.send(
                    request,
                    HttpResponse.BodyHandlers.ofString(
                            StandardCharsets.UTF_8));

            int statusCode = response.statusCode();

            System.out.println(
                    "Login API HTTP status for "
                            + clientName + ": " + statusCode);

            // Handle unsuccessful login
            if (statusCode < 200 || statusCode >= 300) {

                String errorBody = response.body();

                System.err.println(
                        "Login API failed for " + clientName
                                + ". HTTP " + statusCode);

                if (statusCode == 404) {
                    System.err.println(
                            "HTTP 404: Verify auth-url, endpoint path, "
                                    + "and HTTP method against Postman.");
                }

                if (statusCode == 401 || statusCode == 403) {
                    System.err.println(
                            "Authentication rejected. Verify login credentials "
                                    + "and Basic Auth configuration.");
                }

                // Do not log response headers or credentials.
                if (!isBlank(errorBody)) {
                    System.err.println(
                            "Login error response: "
                                    + safeErrorMessage(errorBody));
                }

                return null;
            }

            String responseBody = response.body();

            if (isBlank(responseBody)) {
                System.err.println(
                        "Login API returned an empty response for "
                                + clientName);
                return null;
            }

            // Parse JSON response
            JsonNode root = objectMapper.readTree(responseBody);

            System.out.println(
                    "Login response root fields: " + fieldNames(root));

            JsonNode data = root.path("data");

            System.out.println(
                    "Login response data fields: " + fieldNames(data));

            // Your provided API response contains data.authToken
            String token = extractToken(data);

            // Fallback for other supported response formats
            if (isBlank(token)) {
                token = extractToken(root);
            }

            if (isBlank(token)) {
                System.err.println(
                        "Login succeeded but auth token was not found for "
                                + clientName);
                return null;
            }

            token = normalizeToken(token);

            if (isBlank(token)) {
                System.err.println("Extracted token is empty");
                return null;
            }

            System.out.println(
                    "New authentication token received for "
                            + clientName + ". Token value hidden.");

            System.out.println("TOKEN REFRESH SUCCESSFUL");
            System.out.println("======================================");

            return token;

        } catch (InterruptedException e) {

            Thread.currentThread().interrupt();

            System.err.println(
                    "Login request interrupted for " + clientName);

            return null;

        } catch (IllegalArgumentException e) {

            System.err.println(
                    "Invalid login URL or request configuration for "
                            + clientName);

            return null;

        } catch (Exception e) {

            System.err.println(
                    "Token refresh failed for " + clientName
                            + ": " + e.getClass().getSimpleName());

            return null;
        }
    }

    // =========================================
    // EXTRACT TOKEN
    // =========================================
    private String extractToken(JsonNode parent) {

        if (parent == null || !parent.isObject()) {
            return null;
        }

        String[] fields = {
                "authToken",
                "token",
                "accessToken"
        };

        for (String field : fields) {

            JsonNode node = parent.path(field);

            if (node.isTextual() && !isBlank(node.asText())) {
                return node.asText();
            }
        }

        return null;
    }

    // =========================================
    // FIND CLIENT CONFIGURATION
    // =========================================
    private String findClientPrefix(String clientName) {

        for (int index = 0; index < 100; index++) {

            String prefix = "monitor.clients[" + index + "]";

            String configuredName =
                    getProperty(prefix + ".name");

            if (isBlank(configuredName)) {
                continue;
            }

            if (configuredName.equalsIgnoreCase(clientName.trim())) {
                return prefix;
            }
        }

        return null;
    }

    // =========================================
    // READ PROPERTY
    // =========================================
    private String getProperty(String key) {

        String value = environment.getProperty(key);

        return value == null ? null : value.trim();
    }

    // =========================================
    // NORMALIZE TOKEN
    // =========================================
    private String normalizeToken(String token) {

        if (token == null) {
            return null;
        }

        String normalized = token.trim();

        if (normalized.regionMatches(
                true, 0, "Bearer ", 0, 7)) {

            normalized = normalized.substring(7).trim();
        }

        return normalized;
    }

    // =========================================
    // RESPONSE FIELD NAMES ONLY
    // =========================================
    private String fieldNames(JsonNode node) {

        if (node == null || !node.isObject()) {
            return "not-an-object";
        }

        List<String> names = new ArrayList<>();

        node.fieldNames().forEachRemaining(names::add);

        return names.toString();
    }

    // =========================================
    // SAFE ERROR RESPONSE
    // =========================================
    private String safeErrorMessage(String body) {

        try {
            JsonNode error = objectMapper.readTree(body);

            String message = error.path("message").asText("");

            if (isBlank(message)) {
                message = error.path("error").asText("");
            }

            if (isBlank(message)) {
                return "Response received; details not logged.";
            }

            return message.length() > 300
                    ? message.substring(0, 300)
                    : message;

        } catch (Exception e) {
            return "Non-JSON error response received.";
        }
    }

    // =========================================
    // NULL / EMPTY VALIDATION
    // =========================================
    private boolean isBlank(String value) {

        return value == null || value.isBlank();
    }
}
