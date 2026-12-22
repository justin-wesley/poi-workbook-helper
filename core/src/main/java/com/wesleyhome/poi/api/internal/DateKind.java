package com.wesleyhome.poi.api.internal;

import java.sql.Time;
import java.sql.Timestamp;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.LocalTime;
import java.time.OffsetDateTime;
import java.time.ZonedDateTime;
import java.util.Calendar;
import java.util.Date;
import java.util.stream.Stream;

/** What a type of value says about a day. Excel has a number for all of them. */
public enum DateKind {
    /** First, because it is a java.util.Date as well. So is the timestamp. */
    TIME("h:mm", LocalTime.class, Time.class),
    DATE_TIME("m/d/yy h:mm", LocalDateTime.class, Timestamp.class, ZonedDateTime.class, OffsetDateTime.class),
    DATE("m/d/yy", LocalDate.class, Date.class, Calendar.class);

    /** Because this is asked for every cell. */
    private static final ClassValue<DateKind> KINDS = new ClassValue<>() {
        @Override
        protected DateKind computeValue(Class<?> type) {
            return Stream.of(values()).filter(kind -> Stream.of(kind.types).anyMatch(dateType -> dateType.isAssignableFrom(type))).findFirst().orElse(null);
        }
    };

    /**
     * How Excel shows the value if no style has a number format. Excel has these formats itself, so they do not count as one of
     * the 206 that a workbook can have. That of {@link com.wesleyhome.poi.api.BuiltInStyles#DATE_TIME} does.
     */
    private final String defaultFormat;
    private final Class<?>[] types;

    DateKind(String defaultFormat, Class<?>... types) {
        this.defaultFormat = defaultFormat;
        this.types = types;
    }

    String defaultFormat() {
        return defaultFormat;
    }

    /** Returns null if values of this type are no dates or times. */
    public static DateKind of(Class<?> type) {
        return KINDS.get(type);
    }
}
