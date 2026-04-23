package com.sonnet.wyf.mcpoffice.common.model;

public record ToolErrorResponse(boolean success, String error) {

    public static ToolErrorResponse of(String error) {
        return new ToolErrorResponse(false, error);
    }

}
