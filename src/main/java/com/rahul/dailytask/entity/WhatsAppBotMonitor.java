
package com.rahul.dailytask.entity;

import com.fasterxml.jackson.annotation.JsonProperty;

import jakarta.persistence.*;

import java.time.LocalDateTime;

@Entity
@Table(name = "whatsapp_bot_monitor")
public class WhatsAppBotMonitor {

    public static final String ACTIVE = "ACTIVE";
    public static final String NO_ACTIVITY = "NO_ACTIVITY";
    public static final String API_ERROR = "API_ERROR";
    public static final String AUTH_EXPIRED = "AUTH_EXPIRED";
    public static final String NO_DATA = "NO_DATA";
    public static final String CHECKING = "CHECKING";

    @Id
    @GeneratedValue(strategy = GenerationType.IDENTITY)
    private Long id;

    @Column(nullable = false)
    private String clientName;

    @Column(nullable = false, length = 1000)
    private String apiUrl;

    @JsonProperty(access = JsonProperty.Access.WRITE_ONLY)
    @Column(length = 2000)
    private String token;

    @Column(nullable = false)
    private String status;

    private LocalDateTime lastActivity;

    private LocalDateTime lastChecked;

    private Long inactiveMinutes;

    private Integer statusCode;

    private Long responseTime;

    @Column(length = 500)
    private String message;

    private Boolean active = true;

    public WhatsAppBotMonitor() {
    }

    public WhatsAppBotMonitor(
            String clientName,
            String apiUrl,
            String token) {

        this.clientName = clientName;
        this.apiUrl = apiUrl;
        this.token = token;
        this.status = CHECKING;
        this.active = true;
    }

    public Long getId() {
        return id;
    }

    public void setId(Long id) {
        this.id = id;
    }

    public String getClientName() {
        return clientName;
    }

    public void setClientName(String clientName) {
        this.clientName = clientName;
    }

    public String getApiUrl() {
        return apiUrl;
    }

    public void setApiUrl(String apiUrl) {
        this.apiUrl = apiUrl;
    }

    public String getToken() {
        return token;
    }

    public void setToken(String token) {
        this.token = token;
    }

    public String getStatus() {
        return status;
    }

    public void setStatus(String status) {
        this.status = status;
    }

    public LocalDateTime getLastActivity() {
        return lastActivity;
    }

    public void setLastActivity(LocalDateTime lastActivity) {
        this.lastActivity = lastActivity;
    }

    public LocalDateTime getLastChecked() {
        return lastChecked;
    }

    public void setLastChecked(LocalDateTime lastChecked) {
        this.lastChecked = lastChecked;
    }

    public Long getInactiveMinutes() {
        return inactiveMinutes;
    }

    public void setInactiveMinutes(Long inactiveMinutes) {
        this.inactiveMinutes = inactiveMinutes;
    }

    public Integer getStatusCode() {
        return statusCode;
    }

    public void setStatusCode(Integer statusCode) {
        this.statusCode = statusCode;
    }

    public Long getResponseTime() {
        return responseTime;
    }

    public void setResponseTime(Long responseTime) {
        this.responseTime = responseTime;
    }

    public String getMessage() {
        return message;
    }

    public void setMessage(String message) {
        this.message = message;
    }

    public Boolean getActive() {
        return active;
    }

    public void setActive(Boolean active) {
        this.active = active;
    }

    public boolean isActiveStatus() {
        return ACTIVE.equalsIgnoreCase(status);
    }

    public boolean isNoActivity() {
        return NO_ACTIVITY.equalsIgnoreCase(status);
    }

    public boolean isApiError() {
        return API_ERROR.equalsIgnoreCase(status);
    }

    public boolean isAuthExpired() {
        return AUTH_EXPIRED.equalsIgnoreCase(status);
    }

    public boolean isNoData() {
        return NO_DATA.equalsIgnoreCase(status);
    }

    public boolean isChecking() {
        return CHECKING.equalsIgnoreCase(status);
    }
}
