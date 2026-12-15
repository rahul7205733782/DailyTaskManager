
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

        return ResponseEntity.ok(
                service.getAllClients()
        );
    }


    // =====================================
    // ADD NEW CLIENT
    // =====================================

    @PostMapping("/clients")
    public ResponseEntity<WhatsAppBotMonitor> addClient(
            @RequestBody WhatsAppBotMonitor client) {

        WhatsAppBotMonitor savedClient =
                service.addClient(client);

        return ResponseEntity.ok(savedClient);
    }


    // =====================================
    // CHECK SINGLE CLIENT
    // =====================================

    @PostMapping("/check/{id}")
    public ResponseEntity<WhatsAppBotMonitor> checkClient(
            @PathVariable Long id) {

        WhatsAppBotMonitor client =
                service.getClient(id);

        WhatsAppBotMonitor result =
                service.checkSingleClient(client);

        return ResponseEntity.ok(result);
    }


    // =====================================
    // CHECK ALL CLIENTS
    // =====================================

    @PostMapping("/check-all")
    public ResponseEntity<List<WhatsAppBotMonitor>> checkAllClients() {

        return ResponseEntity.ok(
                service.checkAllClients()
        );
    }


    // =====================================
    // GET ACTIVE CLIENTS
    // =====================================

    @GetMapping("/clients/active")
    public ResponseEntity<List<WhatsAppBotMonitor>> getActiveClients() {

        return ResponseEntity.ok(
                service.getActiveClients()
        );
    }


    // =====================================
    // DELETE CLIENT PERMANENTLY
    // =====================================

    @DeleteMapping("/clients/{id}")
    public ResponseEntity<Void> deleteClient(
            @PathVariable Long id) {

        if (!repository.existsById(id)) {
            return ResponseEntity.notFound().build();
        }

        service.deleteClient(id);

        return ResponseEntity.noContent().build();
    }
}
