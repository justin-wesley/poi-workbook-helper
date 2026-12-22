package com.wesleyhome.poi.api.report;

import com.google.common.base.CaseFormat;
import com.wesleyhome.poi.api.internal.Hyperlink;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;
import org.apache.commons.lang3.StringUtils;
import org.apache.commons.text.WordUtils;

import java.lang.reflect.AnnotatedElement;
import java.lang.reflect.Member;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;
import java.util.function.Function;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public abstract class AbstractAnnotatedColumnConfiguration<T, M extends Member & AnnotatedElement> implements ColumnConfiguration<T> {
    private static final Pattern REFERENCE = Pattern.compile("\\$\\{(raw:)?([^{}]+)}");
    private static final String THIS = "this";
    private final ReportColumn reportColumn;
    private final M annotatedElement;
    private final ReportConfiguration<T> reportConfiguration;
    private final boolean display;
    private final Function<Object, Object> formatter;
    private String columnName;
    private final SafeLazyInitializer<Function<T, Object>> accessorInitializer;
    private final SafeLazyInitializer<String> propertyNameInitializer;
    private final SafeLazyInitializer<String> defaultHeaderInitializer;
    private SafeLazyInitializer<Object> columnValueInitializer;

    public AbstractAnnotatedColumnConfiguration(M annotatedElement, ReportConfiguration<T> reportConfiguration) {
        this.reportColumn = annotatedElement.getAnnotation(ReportColumn.class);
        this.display = this.reportColumn.display();
        this.annotatedElement = annotatedElement;
        this.reportConfiguration = reportConfiguration;
        this.columnName = reportColumn.columnIdentifier();
        //noinspection unchecked
        this.formatter = (Function<Object, Object>) ReflectionHelper.newInstance(reportColumn.formatter());

        this.accessorInitializer = initializer(m->getAccessor(annotatedElement));
        this.propertyNameInitializer = initializer(m-> getPropertyNameFunction().apply(annotatedElement));
        this.defaultHeaderInitializer = initializer(m->getDefaultColumnHeaderNameFunction().apply(annotatedElement));
    }

    public <TY> SafeLazyInitializer<TY> initializer(Function<M, TY> initializer) {
        return new SafeLazyInitializer<TY>() {
            @Override
            protected TY safeInitialize() {
                return initializer.apply(annotatedElement);
            }
        };
    }

    @Override
    public boolean isDisplayed() {
        return this.display;
    }

    @Override
    public String getPropertyName() {
        return this.propertyNameInitializer.get();
    }

    @Override
    public Object getColumnValue(T value) {
        Object formattedValue = getFormattedValue(value);
        return ColumnType.URL.equals(reportColumn.columnType()) ? createHyperlink(value, formattedValue) : formattedValue;
    }

    private Object getFormattedValue(T value) {
        return formatter.apply(this.accessorInitializer.get().apply(value));
    }

    /** The link, only its text if there is no address, or null if there is no text either. */
    private Object createHyperlink(T value, Object formattedValue) {
        String linkText = ValueText.of(formattedValue);
        if (StringUtils.isEmpty(linkText)) {
            return null;
        }
        String url = getUrl(value, formattedValue, linkText);
        return StringUtils.isEmpty(url) ? linkText : new Hyperlink(url, linkText);
    }

    private String getUrl(T value, Object formattedValue, String linkText) {
        if (isNull(reportColumn.urlFormattingText())) {
            return formattedValue instanceof Hyperlink ? ((Hyperlink) formattedValue).getUrl() : linkText;
        }
        return REFERENCE.matcher(reportColumn.urlFormattingText()).replaceAll(reference -> {
            String propertyName = reference.group(2);
            String text = THIS.equals(propertyName) ? linkText : getReferencedText(propertyName, value);
            boolean isRaw = reference.group(1) != null;
            boolean startsTheAddress = reference.start() == 0;
            return Matcher.quoteReplacement(isRaw || startsTheAddress ? text : escape(text));
        });
    }

    /** Escapes everything but the characters that RFC 3986 calls unreserved. */
    private static String escape(String text) {
        // URLEncoder escapes for HTML forms, which differs in these three characters.
        return URLEncoder.encode(text, StandardCharsets.UTF_8).replace("+", "%20").replace("*", "%2A").replace("%7E", "~");
    }

    /** Throws an exception if the address refers to a property that is not a column. */
    void checkReferences() {
        if (ColumnType.URL.equals(getColumnType()) && !isNull(reportColumn.urlFormattingText())) {
            REFERENCE.matcher(reportColumn.urlFormattingText()).results()
                .map(reference -> reference.group(2))
                .filter(propertyName -> !THIS.equals(propertyName))
                .forEach(reportConfiguration::getColumnConfiguration);
        }
    }

    private String getReferencedText(String propertyName, T value) {
        ColumnConfiguration<T> column = reportConfiguration.getColumnConfiguration(propertyName);
        // Not getColumnValue, which would build the link of another URL column and never end if the two refer to each other.
        Object referencedValue = column instanceof AbstractAnnotatedColumnConfiguration
            ? ((AbstractAnnotatedColumnConfiguration<T, ?>) column).getFormattedValue(value)
            : column.getColumnValue(value);
        return ValueText.of(referencedValue);
    }

    protected boolean isNull(String value) {
        return value == null || value.trim().length() == 0 || ReportColumn.NULL.equals(value);
    }

    @Override
    public ColumnType getColumnType() {
        return this.reportColumn.columnType();
    }

    @Override
    public String getColumnHeader() {
        return ReportColumn.NULL.equals(reportColumn.columnHeader()) ? StringUtils.capitalize(getDefaultHeaderName()) : reportColumn.columnHeader();
    }

    protected String getDefaultHeaderName(){
        return defaultHeaderInitializer.get();
    }

    protected Function<M, String> getDefaultColumnHeaderNameFunction() {
        return field-> WordUtils.capitalize(CaseFormat.LOWER_CAMEL.to(
            CaseFormat.UPPER_UNDERSCORE,
            propertyNameInitializer.get()
        ).replace("_", " "));
    }

    @Override
    public String getColumn() {
        return columnName;
    }

    protected abstract Function<M, String> getPropertyNameFunction();

    protected abstract Function<T,Object> getAccessor(M annotatedElement);

    void setColumnName(String columnName) {
        this.columnName = columnName;
    }
}
