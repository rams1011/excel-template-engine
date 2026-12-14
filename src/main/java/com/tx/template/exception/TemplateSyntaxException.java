package com.tx.template.exception;

import java.util.List;

/**
 * The template itself is wrong, whatever the data: an unclosed block, a placeholder that is not one. Nothing is
 * written when this is thrown. Other {@link TemplateException}s are about the data or the files.
 */
public final class TemplateSyntaxException extends TemplateException {

    private final List<String> problems;

    public TemplateSyntaxException(String problem) {
        this(List.of(problem));
    }

    /** @param problems each mistake, at least one */
    public TemplateSyntaxException(List<String> problems) {
        super(problems.size() == 1 ? problems.get(0) : "The template has " + problems.size() + " mistakes: "
                + String.join("; ", problems));
        this.problems = List.copyOf(problems);
    }

    /** Each mistake, with where it is in the template. */
    public List<String> problems() {
        return problems;
    }
}
