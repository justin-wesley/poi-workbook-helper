package com.wesleyhome.poi.api.report;

import java.util.function.Function;

/** Leaves the value as it is. This is the default {@code formatter} of a column. */
public class IdentityFormatter implements Function<Object, Object> {

    @Override
    public Object apply(Object value) {
        return value;
    }
}
