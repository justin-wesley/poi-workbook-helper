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
import java.util.GregorianCalendar;
import java.util.function.Supplier;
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

    /**
     * A value that stays as it is now: a copy of a {@code Date} or {@code Calendar}, which their owner can change, and any other
     * value itself.
     */
    public static Object unchanging(Object value) {
        if (value instanceof Date) {
            return copyOf((Date) value);
        }
        return value instanceof Calendar ? copyOf((Calendar) value) : value;
    }

    private static Date copyOf(Date date) {
        Object clone = cloneOrNull(date::clone);
        if (clone instanceof Date && clone.getClass() == date.getClass()) {
            return (Date) clone;
        } else if (date instanceof Timestamp) {
            Timestamp copy = new Timestamp(date.getTime());
            copy.setNanos(((Timestamp) date).getNanos());
            return copy;
        } else if (date instanceof Time) {
            return new Time(date.getTime());
        }
        return date instanceof java.sql.Date ? new java.sql.Date(date.getTime()) : new Date(date.getTime());
    }

    private static Calendar copyOf(Calendar calendar) {
        Object clone = cloneOrNull(calendar::clone);
        if (clone instanceof Calendar && clone.getClass() == calendar.getClass()) {
            return (Calendar) clone;
        }
        Calendar copy = new GregorianCalendar(calendar.getTimeZone());
        copy.setTimeInMillis(calendar.getTimeInMillis());
        return copy;
    }

    /** Subclasses need not support it. */
    private static Object cloneOrNull(Supplier<Object> clone) {
        try {
            return clone.get();
        } catch (RuntimeException e) {
            return null;
        }
    }

    /** Returns null if values of this type are no dates or times. */
    public static DateKind of(Class<?> type) {
        return KINDS.get(type);
    }
}
