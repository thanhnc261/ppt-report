package com.example.pptreport.exception;

public class InvalidTemplateException extends RuntimeException {
    
    public InvalidTemplateException(String message) {
        super(message);
    }
    
    public InvalidTemplateException(String message, Throwable cause) {
        super(message, cause);
    }
}