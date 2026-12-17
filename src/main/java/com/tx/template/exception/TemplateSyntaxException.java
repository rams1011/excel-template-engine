package com.tx.template.exception;

import java.util.List;

/**
 * Thrown when the template itself is wrong, whatever the data, such as an unclosed block.
 * Nothing is written when it is thrown.
 */
public final class TemplateSyntaxException extends TemplateException {

    private final List<String> problems;

    /**
     * Creates an exception for one mistake.
     *
     * @param problem the mistake and where it is
     */
    public TemplateSyntaxException(String problem) {
        this(List.of(problem));
    }

    /**
     * Creates an exception for one or more mistakes.
     *
     * @param problems each mistake and where it is; at least one
     */
    public TemplateSyntaxException(List<String> problems) {
        super(problems.size() == 1 ? problems.get(0) : "The template has " + problems.size() + " mistakes: "
                + String.join("; ", problems));
        this.problems = List.copyOf(problems);
    }

    /**
     * Returns the mistakes found in the template.
     *
     * @return each mistake with its place in the template
     */
    public List<String> problems() {
        return problems;
    }
}
