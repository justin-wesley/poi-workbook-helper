package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.Link;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import com.wesleyhome.poi.api.TotalsRowFunction;

import java.lang.reflect.Constructor;
import java.lang.reflect.InvocationTargetException;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.util.function.Function;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/** The column that a {@link ReportColumn} annotation describes. */
final class AnnotatedColumn<T> implements AnnotationColumn<T> {
    private static final Pattern REFERENCE = Pattern.compile("\\$\\{(raw:)?([^{}]+)}");
    private static final String THIS = "this";

    private final AnnotatedProperty property;
    private final ReportColumn annotation;
    private final ReportConfiguration<T> reportConfiguration;
    private final Function<Object, Object> formatter;
    private String column;

    AnnotatedColumn(AnnotatedProperty property, ReportConfiguration<T> reportConfiguration) {
        this.property = property;
        this.annotation = property.annotation();
        this.reportConfiguration = reportConfiguration;
        //noinspection unchecked
        this.formatter = (Function<Object, Object>) newInstance(annotation.formatter());
        this.column = annotation.columnIdentifier();
    }

    static <I> I newInstance(Class<I> type) {
        try {
            Constructor<I> constructor = type.getDeclaredConstructor();
            constructor.setAccessible(true);
            return constructor.newInstance();
        } catch (NoSuchMethodException e) {
            throw new IllegalArgumentException(type.getName() + " needs a no-argument constructor", e);
        } catch (InvocationTargetException e) {
            throw new IllegalArgumentException("The constructor of " + type.getName() + " failed", e.getCause());
        } catch (InstantiationException | IllegalAccessException e) {
            throw new IllegalArgumentException("Cannot create " + type.getName(), e);
        }
    }

    @Override
    public boolean isDisplayed() {
        return annotation.display();
    }

    @Override
    public String getPropertyName() {
        return property.name();
    }

    @Override
    public ColumnType getColumnType() {
        return annotation.columnType();
    }

    @Override
    public String getNumberFormat() {
        return ReportColumn.NULL.equals(annotation.numberFormat()) ? null : annotation.numberFormat();
    }

    boolean isWithoutAnnotation() {
        return property.isWithoutAnnotation();
    }

    @Override
    public TotalsRowFunction getTotalFunction() {
        return annotation.totalFunction();
    }

    @Override
    public void checkTotalFunction() {
        TotalsRowFunction function = getTotalFunction();
        // The type of what a formatter returns is not known.
        ColumnType valueType = annotation.formatter() == IdentityFormatter.class ? property.expectedType() : ColumnType.DERIVED;
        if (!AnnotationColumn.canHave(function, getColumnType()) || getColumnType() != ColumnType.FORMULA && !AnnotationColumn.canHave(function, valueType)) {
            throw new IllegalArgumentException(String.format("Property '%s' cannot have the total %s: its values are %s",
                property.name(), function, AnnotationColumn.canHave(function, getColumnType()) ? valueType : getColumnType()));
        }
    }

    @Override
    public String getColumnHeader() {
        return ReportColumn.NULL.equals(annotation.columnHeader()) ? property.defaultHeader() : annotation.columnHeader();
    }

    @Override
    public String getColumn() {
        return column;
    }

    @Override
    public void setColumn(String column) {
        this.column = column;
    }

    @Override
    public Object getColumnValue(T record) {
        Object formattedValue = getFormattedValue(record);
        return getColumnType() == ColumnType.URL ? createLink(record, formattedValue) : formattedValue;
    }

    private Object getFormattedValue(T record) {
        return formatter.apply(property.read(record));
    }

    /** The link, only its text if there is no address, or null if there is no text either. */
    private Object createLink(T record, Object formattedValue) {
        String text = ValueText.of(formattedValue);
        if (text == null || text.isEmpty()) {
            return null;
        }
        String address = getAddress(record, formattedValue, text);
        return address == null || address.isEmpty() ? text : new Link(address, text);
    }

    private String getAddress(T record, Object formattedValue, String linkText) {
        if (!hasAddressTemplate()) {
            return formattedValue instanceof Link ? ((Link) formattedValue).address() : linkText;
        }
        return REFERENCE.matcher(annotation.urlFormattingText()).replaceAll(reference -> {
            String propertyName = reference.group(2);
            String text = THIS.equals(propertyName) ? linkText : getReferencedText(propertyName, record);
            boolean isRaw = reference.group(1) != null;
            boolean startsTheAddress = reference.start() == 0;
            return Matcher.quoteReplacement(isRaw || startsTheAddress ? text : escape(text));
        });
    }

    private boolean hasAddressTemplate() {
        String template = annotation.urlFormattingText();
        return !template.isBlank() && !ReportColumn.NULL.equals(template);
    }

    /** Escapes everything but the characters that RFC 3986 calls unreserved. */
    private static String escape(String text) {
        // URLEncoder escapes for HTML forms, which differs in these three characters.
        return URLEncoder.encode(text, StandardCharsets.UTF_8).replace("+", "%20").replace("*", "%2A").replace("%7E", "~");
    }

    /** Throws an exception if the address refers to a property that is not a column, or to a calculated one. */
    @Override
    public void check() {
        if (getColumnType() == ColumnType.URL && hasAddressTemplate()) {
            REFERENCE.matcher(annotation.urlFormattingText()).results()
                .map(reference -> reference.group(2))
                .filter(propertyName -> !THIS.equals(propertyName))
                .forEach(propertyName -> {
                    if (reportConfiguration.getColumnConfiguration(propertyName) instanceof FormulaColumn) {
                        throw new IllegalArgumentException(String.format(
                            "The link of property '%s' cannot refer to the calculated column '%s', whose values only Excel knows", property.name(), propertyName));
                    }
                });
        }
    }

    private String getReferencedText(String propertyName, T record) {
        ColumnConfiguration<T> referenced = reportConfiguration.getColumnConfiguration(propertyName);
        // Not getColumnValue, which would build the link of another URL column and never end if the two refer to each other.
        Object value = referenced instanceof AnnotatedColumn
            ? ((AnnotatedColumn<T>) referenced).getFormattedValue(record)
            : referenced.getColumnValue(record);
        return ValueText.of(value);
    }
}
