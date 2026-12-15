
package com.rahul.dailytask.repository;

import com.rahul.dailytask.entity.DeletedMonitorClient;
import org.springframework.data.jpa.repository.JpaRepository;
import org.springframework.stereotype.Repository;

@Repository
public interface DeletedMonitorClientRepository
        extends JpaRepository<DeletedMonitorClient, Long> {

    boolean existsByClientNameKey(String clientNameKey);

    void deleteByClientNameKey(String clientNameKey);
}
