package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.internal.DateKind;
import com.wesleyhome.poi.api.report.annotations.ReportColumn;

import java.beans.Introspector;
import java.lang.invoke.MethodType;
import java.lang.reflect.*;
import java.util.*;
import java.util.regex.Pattern;
import java.util.stream.Collectors;
import java.util.stream.Stream;

/** A property of a report class whose field, record component or method is annotated. */
record AnnotatedProperty(String name, ReportColumn annotation, AccessibleObject member) {

    private static final String CAPITAL = "[\\p{Lu}\\p{Lt}]";
    /**
     * Underscores, the place before a capital that follows another character, and the place before the last of several
     * capitals if a word starts there, as in "URLPath". In "userIDs" none does: a single s belongs to the capitals.
     */
    private static final Pattern WORD_BREAK = Pattern.compile(
        "_+|(?<=[^\\p{Lu}\\p{Lt}_])(?=" + CAPITAL + ")|(?<=" + CAPITAL + ")(?=" + CAPITAL + "\\p{Ll})(?!" + CAPITAL + "s(?!\\p{Ll}))");

    @ReportColumn
    private static final Object UNANNOTATED = null;
    private static final ReportColumn DEFAULTS = defaults();

    private static ReportColumn defaults() {
        try {
            return AnnotatedProperty.class.getDeclaredField("UNANNOTATED").getAnnotation(ReportColumn.class);
        } catch (NoSuchFieldException e) {
            throw new IllegalStateException(e);
        }
    }

    /**
     * The annotated properties of the class, or all components of a record or Kotlin data class without any.
     *
     * <p>One property per name, fields before methods and inherited members before the class's own. Fields are in
     * declaration order, but the JVM lists methods in no fixed order, so those are sorted by property name.
     * A subclass member replaces the inherited one, and a field wins over its getter.
     */
    static List<AnnotatedProperty> of(Class<?> reportClass) {
        Map<String, AnnotatedProperty> fields = new LinkedHashMap<>();
        Map<String, AnnotatedProperty> methods = new LinkedHashMap<>();
        for (Class<?> type : withSuperclasses(reportClass)) {
            Stream.of(type.getDeclaredFields())
                .filter(field -> field.isAnnotationPresent(ReportColumn.class))
                .forEach(field -> fields.put(field.getName(), of(field.getName(), field)));
        }
        for (Class<?> type : withSuperclasses(reportClass)) {
            Stream.of(type.getDeclaredMethods())
                // The compiler copies annotations to the bridge methods it adds, for example for a generic superclass.
                .filter(method -> method.isAnnotationPresent(ReportColumn.class) && !method.isBridge())
                .sorted(Comparator.comparing(AnnotatedProperty::nameOf).thenComparing(Method::getName))
                .forEach(method -> addMethod(method, fields, methods));
        }
        List<AnnotatedProperty> properties = new ArrayList<>(fields.values());
        properties.addAll(methods.values());
        if (!properties.isEmpty()) {
            return properties;
        }
        return reportClass.isRecord() ? componentsOf(reportClass)
            : KotlinDataClass.propertiesOf(reportClass).stream().map(field -> withDefaults(field.getName(), field)).toList();
    }

    static boolean hasComponents(Class<?> reportClass) {
        return reportClass.isRecord() || KotlinDataClass.isDataClass(reportClass);
    }

    private static List<AnnotatedProperty> componentsOf(Class<?> recordClass) {
        return Stream.of(recordClass.getRecordComponents())
            .map(component -> withDefaults(component.getName(), component.getAccessor()))
            .toList();
    }

    private static AnnotatedProperty withDefaults(String name, AccessibleObject member) {
        member.setAccessible(true);
        return new AnnotatedProperty(name, DEFAULTS, member);
    }

    /** Whether this is a component of a record or data class without any annotated members. */
    boolean isWithoutAnnotation() {
        return annotation == DEFAULTS;
    }

    private static AnnotatedProperty of(String name, AccessibleObject member) {
        member.setAccessible(true);
        return new AnnotatedProperty(name, member.getAnnotation(ReportColumn.class), member);
    }

    static List<Class<?>> withSuperclasses(Class<?> reportClass) {
        LinkedList<Class<?>> classes = new LinkedList<>();
        for (Class<?> type = reportClass; type != null; type = type.getSuperclass()) {
            classes.addFirst(type);
        }
        return classes;
    }

    private static void addMethod(Method method, Map<String, AnnotatedProperty> fields, Map<String, AnnotatedProperty> methods) {
        if (method.getParameterCount() > 0 || method.getReturnType().equals(Void.TYPE)) {
            throw new IllegalArgumentException("Only a method without parameters that returns a value can be a column: " + method);
        }
        String name = nameOf(method);
        // The accessor of a record component or field such as isActive has the same name as the field.
        if (fields.containsKey(name) || fields.containsKey(method.getName())) {
            return;
        }
        AnnotatedProperty other = methods.put(name, of(name, method));
        if (other != null && !((Method) other.member).getName().equals(method.getName())) {
            throw new IllegalArgumentException(String.format("Property '%s' has two annotated methods: %s and %s", name, other.member, method));
        }
    }

    /** The name without its prefix for a getter, and the method's own name for any other method. */
    private static String nameOf(Method method) {
        String name = method.getName();
        if (hasPrefix(name, "get")) {
            return Introspector.decapitalize(name.substring(3));
        }
        if (hasPrefix(name, "is") && method.getReturnType().equals(Boolean.TYPE)) {
            return Introspector.decapitalize(name.substring(2));
        }
        return name;
    }

    private static boolean hasPrefix(String name, String prefix) {
        return name.length() > prefix.length() && name.startsWith(prefix) && !Character.isLowerCase(name.charAt(prefix.length()));
    }

    /** Passes on what the method throws, a checked exception as the cause of an {@link UndeclaredThrowableException}. */
    Object read(Object record) {
        try {
            return member instanceof Field ? ((Field) member).get(record) : ((Method) member).invoke(record);
        } catch (InvocationTargetException e) {
            if (e.getCause() instanceof Error error) {
                throw error;
            }
            throw e.getCause() instanceof RuntimeException exception ? exception : new UndeclaredThrowableException(e.getCause());
        } catch (IllegalAccessException e) {
            throw new IllegalStateException(e);
        }
    }

    /** The type of column that suits every value, or DERIVED if the values can be of any type. */
    ColumnType expectedType() {
        Class<?> declared = member instanceof Field ? ((Field) member).getType() : ((Method) member).getReturnType();
        Class<?> type = MethodType.methodType(declared).wrap().returnType();
        if (type.isInterface() || type == Object.class) {
            return ColumnType.DERIVED;
        }
        if (Number.class.isAssignableFrom(type)) {
            return ColumnType.DECIMAL;
        }
        return DateKind.of(type) == null ? ColumnType.TEXT : ColumnType.DATE;
    }

    /**
     * The words of the name in capitals: "firstName" becomes "FIRST NAME", "homeURL" becomes "HOME URL", "URLPath" becomes
     * "URL PATH" and "MAX_VALUE" becomes "MAX VALUE".
     */
    String defaultHeader() {
        return splitIntoWords(name).toUpperCase(Locale.ROOT);
    }

    /** Puts spaces between the words of a Java name, as in "Order Line" for "OrderLine". */
    static String splitIntoWords(String name) {
        return WORD_BREAK.splitAsStream(name)
            .filter(word -> !word.isEmpty())
            .collect(Collectors.joining(" "));
    }
}
