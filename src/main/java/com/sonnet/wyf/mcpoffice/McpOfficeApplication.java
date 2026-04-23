package com.sonnet.wyf.mcpoffice;

import org.springframework.boot.SpringApplication;
import org.springframework.boot.autoconfigure.SpringBootApplication;
import org.springframework.boot.context.properties.ConfigurationPropertiesScan;

@SpringBootApplication
@ConfigurationPropertiesScan
public class McpOfficeApplication {

    public static void main(String[] args) {
        SpringApplication.run(McpOfficeApplication.class, args);
    }

}
