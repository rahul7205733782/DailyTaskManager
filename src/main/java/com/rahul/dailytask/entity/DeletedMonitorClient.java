
package com.rahul.dailytask.entity;

import jakarta.persistence.*;
import java.time.LocalDateTime;

@Entity
@Table(
    name = "deleted_monitor_clients",
    uniqueConstraints = {
        @UniqueConstraint(
            name = "uk_deleted_monitor_client_key",
            columnNames = "client_name_key"
        )
    }
)
public class DeletedMonitorClient {

    @Id
    @GeneratedValue(strategy = GenerationType.IDENTITY)
    private Long id;

    @Column(name = "client_name", nullable = false, length = 255)
    private String clientName;

    @Column(
        name = "client_name_key",
        nullable = false,
        unique = true,
        length = 255
    )
    private String clientNameKey;

    @Column(nullable = false)
    private LocalDateTime deletedAt;

    public DeletedMonitorClient() {
    }

    public DeletedMonitorClient(
            String clientName,
            String clientNameKey) {

        this.clientName = clientName;
        this.clientNameKey = clientNameKey;
        this.deletedAt = LocalDateTime.now();
    }

    public Long getId() {
        return id;
    }

    public String getClientName() {
        return clientName;
    }

    public String getClientNameKey() {
        return clientNameKey;
    }

    public LocalDateTime getDeletedAt() {
        return deletedAt;
    }
}
