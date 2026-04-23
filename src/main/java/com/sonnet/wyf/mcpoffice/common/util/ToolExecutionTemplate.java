package com.sonnet.wyf.mcpoffice.common.util;

import com.sonnet.wyf.mcpoffice.common.exception.ToolException;
import com.sonnet.wyf.mcpoffice.common.model.ToolErrorResponse;
import java.util.function.Supplier;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;

public final class ToolExecutionTemplate {

    private static final Logger log = LoggerFactory.getLogger(ToolExecutionTemplate.class);

    private ToolExecutionTemplate() {
    }

    public static Object execute(String toolName, String argumentsSummary, Supplier<Object> supplier) {
        log.info("MCP tool request: tool={}, args={}", toolName, defaultSummary(argumentsSummary));
        try {
            Object result = supplier.get();
            log.info("MCP tool success: tool={}, resultType={}", toolName, result == null ? "null" : result.getClass().getSimpleName());
            return result;
        }
        catch (ToolException ex) {
            log.warn("MCP tool business failure: tool={}, message={}", toolName, ex.getMessage(), ex);
            return ToolErrorResponse.of(ex.getMessage());
        }
        catch (Exception ex) {
            log.error("MCP tool execution failure: tool={}, message={}", toolName, ex.getMessage(), ex);
            return ToolErrorResponse.of("Tool execution failed: " + ex.getMessage());
        }
    }

    private static String defaultSummary(String argumentsSummary) {
        return argumentsSummary == null || argumentsSummary.isBlank() ? "-" : argumentsSummary;
    }

}
