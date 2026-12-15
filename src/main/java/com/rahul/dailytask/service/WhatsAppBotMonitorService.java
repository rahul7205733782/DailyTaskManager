
package com.rahul.dailytask.service;

import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;

import com.rahul.dailytask.entity.WhatsAppBotMonitor;
import com.rahul.dailytask.entity.DeletedMonitorClient;

import com.rahul.dailytask.repository.WhatsAppBotMonitorRepository;
import com.rahul.dailytask.repository.DeletedMonitorClientRepository;

import jakarta.annotation.PostConstruct;

import org.springframework.beans.factory.annotation.Value;
import org.springframework.core.env.Environment;
import org.springframework.scheduling.annotation.Scheduled;
import org.springframework.stereotype.Service;
import org.springframework.transaction.annotation.Transactional;

import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;

import java.time.Duration;
import java.time.Instant;
import java.time.LocalDateTime;
import java.time.ZoneId;

import java.time.format.DateTimeParseException;

import java.util.ArrayList;
import java.util.List;
import java.util.Locale;

@Service
public class WhatsAppBotMonitorService {

    private final WhatsAppBotMonitorRepository repository;

    private final DeletedMonitorClientRepository deletedClientRepository;

    private final ObjectMapper objectMapper;

    private final Environment environment;

    private final HttpClient httpClient;

    private final TokenRefreshService tokenRefreshService;

    @Value("${whatsapp.monitor.inactive-minutes:15}")
    private long inactiveMinutesLimit;

    private static final ZoneId INDIA_ZONE =
            ZoneId.of("Asia/Kolkata");


    // =========================================
    // CONSTRUCTOR
    // =========================================

    public WhatsAppBotMonitorService(
            WhatsAppBotMonitorRepository repository,
            DeletedMonitorClientRepository deletedClientRepository,
            ObjectMapper objectMapper,
            Environment environment,
            TokenRefreshService tokenRefreshService) {

        this.repository = repository;
        this.deletedClientRepository = deletedClientRepository;
        this.objectMapper = objectMapper;
        this.environment = environment;
        this.tokenRefreshService = tokenRefreshService;

        this.httpClient = HttpClient.newBuilder()
                .connectTimeout(Duration.ofSeconds(15))
                .version(HttpClient.Version.HTTP_1_1)
                .build();
    }


    // =========================================
    // NORMALIZE CLIENT NAME
    // =========================================

    private String normalizeClientName(String clientName) {

        if (clientName == null || clientName.isBlank()) {
            throw new IllegalArgumentException(
                    "Client name is required"
            );
        }

        return clientName.trim().toLowerCase(Locale.ROOT);
    }


    // =========================================
    // LOAD CONFIGURED CLIENTS
    // =========================================

    @PostConstruct
    public void loadConfiguredClients() {

        int index = 0;
        int loadedCount = 0;
        int skippedCount = 0;

        while (index < 100) {

            String prefix = "monitor.clients[" + index + "]";

            String name =
                    environment.getProperty(prefix + ".name");

            String apiUrl =
                    environment.getProperty(prefix + ".api-url");

            String configuredToken =
                    environment.getProperty(prefix + ".token");

            index++;

            if (name == null || name.isBlank()
                    || apiUrl == null || apiUrl.isBlank()) {

                continue;
            }

            try {

                String clientKey = normalizeClientName(name);

                // IMPORTANT:
                // Do not recreate a client that was deleted
                // from the frontend.

                if (deletedClientRepository
                        .existsByClientNameKey(clientKey)) {

                    System.out.println(
                            "Skipping deleted client: " + name
                    );

                    skippedCount++;
                    continue;
                }

                WhatsAppBotMonitor client = repository
                        .findByClientNameIgnoreCase(name)
                        .orElseGet(WhatsAppBotMonitor::new);

                client.setClientName(name);
                client.setApiUrl(apiUrl);

                // Do not overwrite an existing database token.
                if ((client.getToken() == null
                        || client.getToken().isBlank())
                        && configuredToken != null
                        && !configuredToken.isBlank()) {

                    client.setToken(configuredToken.trim());
                }

                client.setActive(true);

                if (client.getStatus() == null) {
                    client.setStatus(
                            WhatsAppBotMonitor.CHECKING
                    );
                }

                repository.save(client);

                loadedCount++;

                System.out.println(
                        "Monitor client loaded: " + name
                );

            } catch (Exception e) {

                System.err.println(
                        "Could not load client " + name
                                + ": "
                                + e.getClass().getSimpleName()
                );
            }
        }

        System.out.println(
                "Configured clients loaded: " + loadedCount
        );

        System.out.println(
                "Deleted clients skipped: " + skippedCount
        );
    }


    // =========================================
    // GET ALL CLIENTS
    // =========================================

    public List<WhatsAppBotMonitor> getAllClients() {

        return repository.findAll(
                org.springframework.data.domain.Sort
                        .by(
                                org.springframework.data.domain.Sort.Direction.ASC,
                                "clientName"
                        )
        );
    }


    // =========================================
    // GET ACTIVE CLIENTS
    // =========================================

    public List<WhatsAppBotMonitor> getActiveClients() {

        return repository.findByActiveTrue();
    }


    // =========================================
    // GET SINGLE CLIENT
    // =========================================

    public WhatsAppBotMonitor getClient(Long id) {

        return repository.findById(id)
                .orElseThrow(() ->
                        new RuntimeException(
                                "WhatsApp client not found: " + id
                        )
                );
    }


    // =========================================
    // ADD CLIENT
    // =========================================

    @Transactional
    public WhatsAppBotMonitor addClient(
            WhatsAppBotMonitor client) {

        if (client.getClientName() == null
                || client.getClientName().isBlank()) {

            throw new IllegalArgumentException(
                    "Client name is required"
            );
        }

        if (client.getApiUrl() == null
                || client.getApiUrl().isBlank()) {

            throw new IllegalArgumentException(
                    "API URL is required"
            );
        }

        String clientKey =
                normalizeClientName(client.getClientName());

        // Remove the deletion marker if this client
        // is being intentionally added again.

        deletedClientRepository.deleteByClientNameKey(clientKey);

        client.setId(null);
        client.setClientName(client.getClientName().trim());

        client.setStatus(WhatsAppBotMonitor.CHECKING);
        client.setActive(true);

        client.setLastActivity(null);
        client.setLastChecked(null);
        client.setInactiveMinutes(null);
        client.setStatusCode(null);
        client.setResponseTime(null);
        client.setMessage(null);

        return repository.save(client);
    }


    // =========================================
    // DELETE CLIENT PERMANENTLY
    // =========================================

    @Transactional
    public void deleteClient(Long id) {

        WhatsAppBotMonitor client = repository.findById(id)
                .orElseThrow(() ->
                        new RuntimeException(
                                "WhatsApp client not found: " + id
                        )
                );

        String clientKey =
                normalizeClientName(client.getClientName());

        // First save the deletion record.
        // This prevents startup from recreating the client.

        if (!deletedClientRepository
                .existsByClientNameKey(clientKey)) {

            DeletedMonitorClient deletedClient =
                    new DeletedMonitorClient(
                            client.getClientName(),
                            clientKey
                    );

            deletedClientRepository.save(deletedClient);
        }

        // Then delete the actual monitoring record.

        repository.delete(client);

        System.out.println(
                "Client permanently deleted: "
                        + client.getClientName()
        );
    }


    // =========================================
    // CHECK ALL CLIENTS
    // =========================================

    public List<WhatsAppBotMonitor> checkAllClients() {

        List<WhatsAppBotMonitor> clients =
                repository.findByActiveTrue();

        List<WhatsAppBotMonitor> results =
                new ArrayList<>();

        for (WhatsAppBotMonitor client : clients) {

            try {

                results.add(
                        checkAndRefreshIfExpired(client)
                );

            } catch (Exception e) {

                System.err.println(
                        "Check failed for "
                                + client.getClientName()
                                + ": "
                                + e.getClass().getSimpleName()
                );

                client.setStatus(
                        WhatsAppBotMonitor.API_ERROR
                );

                client.setLastChecked(
                        LocalDateTime.now(INDIA_ZONE)
                );

                client.setMessage(
                        "Monitoring check failed"
                );

                results.add(repository.save(client));
            }
        }

        return results;
    }


    // =========================================
    // CHECK SINGLE CLIENT
    // =========================================

    public WhatsAppBotMonitor checkSingleClient(
            WhatsAppBotMonitor client) {

        return checkAndRefreshIfExpired(client);
    }


    // =========================================
    // CHECK CLIENT API
    // =========================================

    public WhatsAppBotMonitor checkClient(
            WhatsAppBotMonitor client) {

        long startTime = System.currentTimeMillis();

        LocalDateTime checkTime =
                LocalDateTime.now(INDIA_ZONE);

        client.setLastChecked(checkTime);

        client.setStatus(
                WhatsAppBotMonitor.CHECKING
        );

        repository.save(client);

        try {

            if (client.getApiUrl() == null
                    || client.getApiUrl().isBlank()) {

                return updateError(
                        client,
                        WhatsAppBotMonitor.API_ERROR,
                        "API URL is missing",
                        null,
                        startTime
                );
            }

            HttpRequest.Builder builder =
                    HttpRequest.newBuilder()
                            .uri(URI.create(client.getApiUrl()))
                            .timeout(Duration.ofSeconds(30))
                            .header("Accept", "application/json")
                            .header(
                                    "User-Agent",
                                    "DailyTaskManager"
                            );

            if (client.getToken() != null
                    && !client.getToken().isBlank()) {

                String token = client.getToken().trim();

                // Avoid adding Bearer twice.

                if (token.regionMatches(
                        true, 0, "Bearer ", 0, 7)) {

                    token = token.substring(7).trim();
                }

                builder.header(
                        "Authorization",
                        "Bearer " + token
                );
            }

            HttpRequest request =
                    builder.GET().build();

            HttpResponse<String> response =
                    httpClient.send(
                            request,
                            HttpResponse.BodyHandlers.ofString()
                    );

            long responseTime =
                    System.currentTimeMillis() - startTime;

            int statusCode = response.statusCode();

            client.setStatusCode(statusCode);
            client.setResponseTime(responseTime);

            // 401 and 403 trigger token refresh
            // in checkAndRefreshIfExpired().

            if (statusCode == 401 || statusCode == 403) {

                return updateError(
                        client,
                        WhatsAppBotMonitor.AUTH_EXPIRED,
                        "Authentication expired or unauthorized",
                        responseTime,
                        startTime
                );
            }

            if (statusCode < 200 || statusCode >= 300) {

                return updateError(
                        client,
                        WhatsAppBotMonitor.API_ERROR,
                        "API returned HTTP " + statusCode,
                        responseTime,
                        startTime
                );
            }

            String responseBody = response.body();

            if (responseBody == null
                    || responseBody.isBlank()) {

                return updateError(
                        client,
                        WhatsAppBotMonitor.API_ERROR,
                        "API returned empty response",
                        responseTime,
                        startTime
                );
            }

            JsonNode root =
                    objectMapper.readTree(responseBody);

            JsonNode resultArray =
                    root.path("data").path("result");

            if (!resultArray.isArray()
                    || resultArray.isEmpty()) {

                client.setStatus(
                        WhatsAppBotMonitor.NO_DATA
                );

                client.setMessage(
                        "No chat activity data available"
                );

                client.setInactiveMinutes(null);
                client.setLastChecked(checkTime);

                return repository.save(client);
            }

            Instant latestActivity =
                    findLatestUpdatedAt(resultArray);

            if (latestActivity == null) {

                client.setStatus(
                        WhatsAppBotMonitor.NO_DATA
                );

                client.setMessage(
                        "No valid updatedAt found"
                );

                client.setInactiveMinutes(null);
                client.setLastChecked(checkTime);

                return repository.save(client);
            }

            long inactiveMinutes =
                    Duration.between(
                            latestActivity,
                            Instant.now()
                    ).toMinutes();

            if (inactiveMinutes < 0) {
                inactiveMinutes = 0;
            }

            client.setLastActivity(
                    latestActivity
                            .atZone(INDIA_ZONE)
                            .toLocalDateTime()
            );

            client.setInactiveMinutes(inactiveMinutes);

            if (inactiveMinutes < inactiveMinutesLimit) {

                client.setStatus(
                        WhatsAppBotMonitor.ACTIVE
                );

                client.setMessage(
                        "Bot activity detected"
                );

            } else {

                client.setStatus(
                        WhatsAppBotMonitor.NO_ACTIVITY
                );

                client.setMessage(
                        "No activity for "
                                + inactiveMinutes
                                + " minutes"
                );
            }

            client.setLastChecked(checkTime);

            return repository.save(client);

        } catch (DateTimeParseException e) {

            return updateError(
                    client,
                    WhatsAppBotMonitor.API_ERROR,
                    "Invalid updatedAt format",
                    null,
                    startTime
            );

        } catch (InterruptedException e) {

            Thread.currentThread().interrupt();

            return updateError(
                    client,
                    WhatsAppBotMonitor.API_ERROR,
                    "API request interrupted",
                    null,
                    startTime
            );

        } catch (Exception e) {

            System.err.println(
                    "API check failed for "
                            + client.getClientName()
                            + ": "
                            + e.getClass().getSimpleName()
            );

            return updateError(
                    client,
                    WhatsAppBotMonitor.API_ERROR,
                    "Unable to connect to monitoring API",
                    null,
                    startTime
            );
        }
    }


    // =========================================
    // TOKEN REFRESH
    // =========================================

    private WhatsAppBotMonitor checkAndRefreshIfExpired(
            WhatsAppBotMonitor client) {

        // First check the currently stored token.

        WhatsAppBotMonitor checked =
                checkClient(client);

        // Do not refresh for other statuses.

        if (!WhatsAppBotMonitor.AUTH_EXPIRED.equals(
                checked.getStatus())) {

            return checked;
        }

        System.out.println(
                "Authentication expired for "
                        + checked.getClientName()
                        + ". Attempting token refresh."
        );

        try {

            String newToken =
                    tokenRefreshService.fetchNewToken(checked);

            if (newToken == null || newToken.isBlank()) {

                checked.setStatus(
                        WhatsAppBotMonitor.AUTH_EXPIRED
                );

                checked.setMessage(
                        "Token refresh failed; previous token retained"
                );

                return repository.save(checked);
            }

            // Save refreshed token.

            checked.setToken(newToken.trim());

            checked.setMessage(
                    "Token refreshed; verifying All Chat API"
            );

            repository.save(checked);

            // Verify refreshed token.

            WhatsAppBotMonitor verification =
                    checkClient(checked);

            System.out.println(
                    "Token verification for "
                            + checked.getClientName()
                            + ": "
                            + verification.getStatus()
            );

            return verification;

        } catch (Exception e) {

            System.err.println(
                    "Token refresh failed for "
                            + checked.getClientName()
                            + ": "
                            + e.getClass().getSimpleName()
            );

            checked.setStatus(
                    WhatsAppBotMonitor.AUTH_EXPIRED
            );

            checked.setMessage(
                    "Token refresh or verification failed"
            );

            return repository.save(checked);
        }
    }


    // =========================================
    // SCHEDULED TOKEN REFRESH
    // =========================================

    @Scheduled(
        cron = "0 0 0,6,9,10,19,22 * * *",
        zone = "Asia/Kolkata"
    )
    public void refreshExpiredTokens() {

        boolean enabled =
                environment.getProperty(
                        "whatsapp.monitor.token-refresh-enabled",
                        Boolean.class,
                        true
                );

        if (!enabled) {

            System.out.println(
                    "Scheduled token checks are disabled."
            );

            return;
        }

        System.out.println(
                "Scheduled monitoring job started: "
                        + LocalDateTime.now(INDIA_ZONE)
        );

        List<WhatsAppBotMonitor> clients =
                repository.findByActiveTrue();

        for (WhatsAppBotMonitor client : clients) {

            try {

                WhatsAppBotMonitor result =
                        checkAndRefreshIfExpired(client);

                System.out.println(
                        "Scheduled check completed for "
                                + client.getClientName()
                                + ": "
                                + result.getStatus()
                );

            } catch (Exception e) {

                System.err.println(
                        "Scheduled check failed for "
                                + client.getClientName()
                                + ": "
                                + e.getClass().getSimpleName()
                );
            }
        }

        System.out.println(
                "Scheduled monitoring job completed."
        );
    }


    // =========================================
    // FIND LATEST UPDATED AT
    // =========================================

    private Instant findLatestUpdatedAt(
            JsonNode resultArray) {

        Instant latest = null;

        for (JsonNode item : resultArray) {

            String updatedAt =
                    item.path("updatedAt").asText(null);

            if (updatedAt == null || updatedAt.isBlank()) {
                continue;
            }

            try {

                Instant current =
                        Instant.parse(updatedAt);

                if (latest == null
                        || current.isAfter(latest)) {

                    latest = current;
                }

            } catch (DateTimeParseException e) {

                System.err.println(
                        "Invalid updatedAt value skipped."
                );
            }
        }

        return latest;
    }


    // =========================================
    // UPDATE ERROR
    // =========================================

    private WhatsAppBotMonitor updateError(
            WhatsAppBotMonitor client,
            String status,
            String message,
            Long responseTime,
            long startTime) {

        client.setStatus(status);
        client.setMessage(message);

        client.setLastChecked(
                LocalDateTime.now(INDIA_ZONE)
        );

        if (responseTime != null) {

            client.setResponseTime(responseTime);

        } else {

            client.setResponseTime(
                    System.currentTimeMillis() - startTime
            );
        }

        return repository.save(client);
    }
}
