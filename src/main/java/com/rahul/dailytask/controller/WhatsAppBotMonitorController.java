
package com.rahul.dailytask.controller;

import com.rahul.dailytask.entity.WhatsAppBotMonitor;
import com.rahul.dailytask.repository.WhatsAppBotMonitorRepository;
import com.rahul.dailytask.service.WhatsAppBotMonitorService;

import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;

import java.util.List;

@RestController
@RequestMapping("/api/whatsapp-monitor")
@CrossOrigin(origins = "*")
public class WhatsAppBotMonitorController {

    private final WhatsAppBotMonitorService service;
    private final WhatsAppBotMonitorRepository repository;

    public WhatsAppBotMonitorController(
            WhatsAppBotMonitorService service,
            WhatsAppBotMonitorRepository repository) {

        this.service = service;
        this.repository = repository;
    }

    // =====================================
    // GET ALL CLIENTS
    // =====================================
    @GetMapping("/clients")
    public ResponseEntity<List<WhatsAppBotMonitor>> getAllClients() {

        return ResponseEntity.ok(repository.findAll());
    }

    // =====================================
    // ADD NEW CLIENT
    // =====================================
    @PostMapping("/clients")
    public ResponseEntity<WhatsAppBotMonitor> addClient(
            @RequestBody WhatsAppBotMonitor client) {

        client.setId(null);
        client.setStatus(WhatsAppBotMonitor.CHECKING);
        client.setActive(true);
        client.setLastActivity(null);
        client.setLastChecked(null);
        client.setInactiveMinutes(null);
        client.setStatusCode(null);
        client.setResponseTime(null);
        client.setMessage(null);

        WhatsAppBotMonitor savedClient = repository.save(client);

        return ResponseEntity.ok(savedClient);
    }

    // =====================================
    // CHECK SINGLE CLIENT + TOKEN REFRESH
    // =====================================
    @PostMapping("/check/{id}")
    public ResponseEntity<WhatsAppBotMonitor> checkClient(
            @PathVariable Long id) {

        WhatsAppBotMonitor client = repository.findById(id)
                .orElseThrow(() -> new RuntimeException(
                        "WhatsApp client not found with id: " + id));

        // IMPORTANT:
        // This method checks authentication and refreshes
        // the token automatically if HTTP 401 or 403 occurs.
        WhatsAppBotMonitor result =
                service.checkSingleClient(client);

        return ResponseEntity.ok(result);
    }

    // =====================================
    // CHECK ALL CLIENTS + TOKEN REFRESH
    // =====================================
    @PostMapping("/check-all")
    public ResponseEntity<List<WhatsAppBotMonitor>> checkAllClients() {

        List<WhatsAppBotMonitor> results =
                service.checkAllClients();

        return ResponseEntity.ok(results);
    }

    // =====================================
    // GET ACTIVE CLIENTS
    // =====================================
    @GetMapping("/clients/active")
    public ResponseEntity<List<WhatsAppBotMonitor>> getActiveClients() {

        return ResponseEntity.ok(repository.findByActiveTrue());
    }

    // =====================================
    // DELETE CLIENT
    // =====================================
    @DeleteMapping("/clients/{id}")
    public ResponseEntity<Void> deleteClient(
            @PathVariable Long id) {

        if (!repository.existsById(id)) {
            return ResponseEntity.notFound().build();
        }

        repository.deleteById(id);

        return ResponseEntity.noContent().build();
    }
}
