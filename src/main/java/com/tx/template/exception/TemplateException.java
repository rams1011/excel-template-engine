package com.tx.template.exception;

/** Wraps I/O failures and invalid template markup (unbalanced block markers, etc.). */
public class TemplateException extends RuntimeException {

    public TemplateException(String message) {
        super(message);
    }

    public TemplateException(String message, Throwable cause) {
        super(message, cause);
    }
}
