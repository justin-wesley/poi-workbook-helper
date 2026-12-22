package com.wesleyhome.poi.api.report;

import java.lang.reflect.Field;
import java.lang.reflect.Method;
import java.lang.reflect.Modifier;
import java.util.Arrays;
import java.util.Comparator;
import java.util.List;
import java.util.Optional;
import java.util.stream.IntStream;
import java.util.stream.Stream;

/**
 * Finds the properties in the primary constructor of a Kotlin data class, without needing Kotlin.
 *
 * <p>Their names are not in the constructor, but the compiler writes their fields first, in the same order. How many there
 * are follows from {@code copy}, which has a parameter for each, and from {@code component1()} and so on.
 */
final class KotlinDataClass {

    private KotlinDataClass() {
    }

    static boolean isDataClass(Class<?> type) {
        return !fieldsOf(type).isEmpty();
    }

    /**
     * The fields of the properties in the primary constructor, or none if this is not a data class.
     *
     * @throws IllegalArgumentException if Java cannot see the real type of one of them
     */
    static List<Field> propertiesOf(Class<?> type) {
        List<Field> fields = fieldsOf(type);
        for (int i = 0; i < fields.size(); i++) {
            // The name of a function has a hyphen if it returns a value class.
            if (componentName(type, i + 1).orElseThrow().contains("-")) {
                throw new IllegalArgumentException(String.format("The property '%s' of %s is an unsigned number or of another Kotlin value class, "
                    + "which Java cannot tell from the value inside. Add @ReportColumn to the other properties, and to a function that returns this one as another type",
                    fields.get(i).getName(), type.getName()));
            }
        }
        return fields;
    }

    private static List<Field> fieldsOf(Class<?> type) {
        if (Stream.of(type.getAnnotations()).noneMatch(annotation -> annotation.annotationType().getName().equals("kotlin.Metadata"))) {
            return List.of();
        }
        List<Field> fields = Stream.of(type.getDeclaredFields()).filter(field -> !Modifier.isStatic(field.getModifiers())).toList();
        // A class can have more functions with the name copy.
        return Stream.of(type.getDeclaredMethods())
            .filter(method -> method.getName().matches("copy(-.*)?") && method.getReturnType() == type && isCopyOf(fields, method))
            .map(Method::getParameterCount)
            .filter(count -> IntStream.rangeClosed(1, count).allMatch(number -> componentName(type, number).isPresent()))
            .max(Comparator.naturalOrder())
            .map(count -> fields.subList(0, count))
            .orElse(List.of());
    }

    /** The name of the function component1 and so on, to which the compiler adds something if it is internal or returns a value class. */
    private static Optional<String> componentName(Class<?> type, int number) {
        return Stream.of(type.getDeclaredMethods()).map(Method::getName).filter(name -> name.matches("component" + number + "([$-].*)?")).findFirst();
    }

    private static boolean isCopyOf(List<Field> fields, Method copy) {
        List<Class<?>> types = Arrays.asList(copy.getParameterTypes());
        return types.size() <= fields.size() && types.equals(fields.stream().limit(types.size()).map(Field::getType).toList());
    }
}
