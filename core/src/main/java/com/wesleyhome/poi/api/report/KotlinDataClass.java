package com.wesleyhome.poi.api.report;

import java.lang.reflect.Constructor;
import java.lang.reflect.Field;
import java.lang.reflect.Method;
import java.lang.reflect.Modifier;
import java.util.Arrays;
import java.util.Comparator;
import java.util.List;
import java.util.regex.Pattern;
import java.util.stream.IntStream;
import java.util.stream.Stream;

/**
 * Finds the properties in the primary constructor of a Kotlin data class, without needing Kotlin.
 *
 * <p>Java does not see the names of its parameters, but the compiler writes a field for each of them, in the same order.
 * Synthetic fields, which hold what an interface is delegated to, can come before these, and the fields of other properties
 * come after them. How many parameters there are follows from {@code copy$default}. The compiler adds it to
 * every data class, and otherwise only to a function {@code copy} with default values.
 */
final class KotlinDataClass {
    /** The name has something in between if copy is internal or takes a value class. */
    private static final Pattern COPY_DEFAULT = Pattern.compile("copy([$-].*)?\\$default");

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
            // The name has a hyphen if the function returns a value class. There can be another one without, which is for Java.
            if (componentNames(type, i + 1).anyMatch(name -> name.contains("-"))) {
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
        List<Field> fields = Stream.of(type.getDeclaredFields()).filter(field -> !Modifier.isStatic(field.getModifiers()) && !field.isSynthetic()).toList();
        // The class can have further functions copy with default values.
        return Stream.of(type.getDeclaredMethods())
            .filter(method -> COPY_DEFAULT.matcher(method.getName()).matches())
            .map(KotlinDataClass::typesToCopy)
            .filter(types -> types.size() <= fields.size() && types.equals(fields.stream().limit(types.size()).map(Field::getType).toList()))
            .filter(types -> IntStream.rangeClosed(1, types.size()).allMatch(number -> componentNames(type, number).findAny().isPresent()))
            .filter(types -> type.isLocalClass() || hasConstructor(type, types))
            .map(List::size)
            .max(Comparator.naturalOrder())
            .map(count -> fields.subList(0, count))
            .orElse(List.of());
    }

    /** A local class can have more parameters, for the variables that it uses. */
    private static boolean hasConstructor(Class<?> type, List<Class<?>> types) {
        return Stream.of(type.getDeclaredConstructors()).map(Constructor::getParameterTypes).map(Arrays::asList).anyMatch(types::equals);
    }

    private static List<Class<?>> typesToCopy(Method copyDefault) {
        return Arrays.asList(copyDefault.getParameterTypes()).subList(1, 1 + countToCopy(copyDefault.getParameterCount()));
    }

    /**
     * How many of the parameters of copy$default are those of copy. The compiler puts the object before them, and after them an
     * int for each 32 of them or a part of that, and an Object.
     */
    static int countToCopy(int parameterCount) {
        int withInts = parameterCount - 2;
        return withInts - (withInts + 32) / 33;
    }

    /** The names of the functions component1 and so on, to which the compiler adds something if they are internal or return a value class. */
    private static Stream<String> componentNames(Class<?> type, int number) {
        return Stream.of(type.getDeclaredMethods()).map(Method::getName).filter(name -> name.matches("component" + number + "([$-].*)?"));
    }
}
