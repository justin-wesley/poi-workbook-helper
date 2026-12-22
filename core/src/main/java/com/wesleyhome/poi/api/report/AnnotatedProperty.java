package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.report.annotations.ReportColumn;

import java.beans.Introspector;
import java.lang.reflect.*;
import java.util.*;
import java.util.stream.Stream;

/** A property of a report class whose field, record component or method is annotated. */
record AnnotatedProperty(String name, ReportColumn annotation, AccessibleObject member) {

    /**
     * One property per name, fields before methods and inherited members before the class's own. Fields are in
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
        return properties;
    }

    private static AnnotatedProperty of(String name, AccessibleObject member) {
        member.setAccessible(true);
        return new AnnotatedProperty(name, member.getAnnotation(ReportColumn.class), member);
    }

    private static List<Class<?>> withSuperclasses(Class<?> reportClass) {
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

    Object read(Object record) {
        try {
            return member instanceof Field ? ((Field) member).get(record) : ((Method) member).invoke(record);
        } catch (IllegalAccessException | InvocationTargetException e) {
            throw new RuntimeException(e);
        }
    }

    /**
     * The name in capitals, with a space for an underscore and before every capital letter: "firstName" becomes "FIRST
     * NAME", and "homeURL" becomes "HOME U R L". Of the letters outside A to Z, only the first one of a word changes.
     */
    String defaultHeader() {
        StringBuilder header = new StringBuilder();
        boolean startsWord = true;
        for (int i = 0; i < name.length(); i += Character.charCount(name.codePointAt(i))) {
            int letter = name.codePointAt(i);
            boolean isCapital = letter >= 'A' && letter <= 'Z';
            if (letter == '_') {
                header.append(' ');
            } else if (isCapital) {
                header.append(i > 0 ? " " : "").appendCodePoint(letter);
            } else {
                boolean isLowerCase = letter >= 'a' && letter <= 'z';
                header.appendCodePoint(startsWord || isLowerCase ? Character.toTitleCase(letter) : letter);
            }
            startsWord = letter == '_';
        }
        return header.toString();
    }
}
