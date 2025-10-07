package com.example.pptreport.exception;

public class PowerPointProcessingException extends RuntimeException {
    
    public PowerPointProcessingException(String message) {
        super(message);
    }
    
    public PowerPointProcessingException(String message, Throwable cause) {
        super(message, cause);
    }
}