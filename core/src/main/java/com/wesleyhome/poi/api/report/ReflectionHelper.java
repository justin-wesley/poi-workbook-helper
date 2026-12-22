package com.wesleyhome.poi.api.report;

import java.beans.Introspector;
import java.lang.annotation.Annotation;
import java.lang.reflect.*;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.function.Function;
import java.util.function.Predicate;
import java.util.stream.Stream;

import static java.util.stream.Collectors.*;

final class ReflectionHelper {

    /**
     * One member per property, fields before methods and inherited members before the class's own. Fields are in
     * declaration order, but the JVM lists methods in no fixed order, so those are sorted by property name.
     * A subclass member replaces the inherited one, and a field wins over its getter.
     */
    public static <A extends Annotation, M extends Member & AnnotatedElement> List<M> getAnnotatedMembers(Class<?> annotatedClass, Class<A> annotationClass) {
        Map<String, M> fields = new LinkedHashMap<>();
        getFields(annotatedClass, null, annotatedPredicate(annotationClass)).forEach(f -> fields.put(f.getName(), (M) f));
        Map<String, M> methods = new LinkedHashMap<>();
        for (Method method : getAnnotatedMethods(annotatedClass, annotationClass)) {
            if (method.getParameterCount() > 0 || method.getReturnType().equals(Void.TYPE)) {
                throw new IllegalArgumentException("Only a method without parameters that returns a value can be a column: " + method);
            }
            String propertyName = getPropertyName(method);
            // The accessor of a record component or field such as isActive has the same name as the field.
            if (fields.containsKey(propertyName) || fields.containsKey(method.getName())) {
                continue;
            }
            M other = methods.put(propertyName, (M) method);
            if (other != null && !other.getName().equals(method.getName())) {
                throw new IllegalArgumentException(String.format("Property '%s' has two annotated methods: %s and %s", propertyName, other, method));
            }
        }
        List<M> members = new ArrayList<>(fields.values());
        members.addAll(methods.values());
        return members;
    }

    /** Superclass before subclass, and in each class by property name. */
    private static List<Method> getAnnotatedMethods(Class<?> annotatedClass, Class<? extends Annotation> annotationClass) {
        Class<?> superclass = annotatedClass.getSuperclass();
        List<Method> methods = superclass == null ? new ArrayList<>() : getAnnotatedMethods(superclass, annotationClass);
        Stream.of(annotatedClass.getDeclaredMethods())
            // The compiler copies annotations to the bridge methods it adds, for example for a generic superclass.
            .filter(method -> method.isAnnotationPresent(annotationClass) && !method.isBridge())
            .sorted(Comparator.comparing(ReflectionHelper::getPropertyName).thenComparing(Method::getName))
            .forEach(methods::add);
        return methods;
    }

    /** The name without its prefix for a getter, and the method's own name for any other method. */
    public static String getPropertyName(Method method) {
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

    public static <T> T newInstance(Class<T> type) {
        try {
            Constructor<T> constructor = type.getDeclaredConstructor();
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

    public static List<Method> getAllMethods(Class<?> startClass, Class<?> traverseToClass) {
        return getMethods(startClass, traverseToClass, truePredicate());
    }

    public static List<Method> getMethods(Class<?> startClass, Class<?> traverseToClass, Predicate<Method> methodPredicate) {
        return getMembers(startClass, traverseToClass, Class::getDeclaredMethods, methodPredicate);
    }

    public static List<Field> getAllFields(Class<?> startClass, Class<?> traverseToClass) {
        return getFields(startClass, traverseToClass, truePredicate());
    }

    public static List<Field> getFields(Class<?> startClass, Class<?> traverseToClass, Predicate<Field> methodPredicate) {
        return getMembers(startClass, traverseToClass, Class::getDeclaredFields, methodPredicate);
    }

    private static <M extends AccessibleObject> List<M> getMembers(Class<?> holdingClass, Class<?> traverseToClass, Function<Class<?>, M[]> memberSupplierFunction, Predicate<M> filterPredicate) {
        List<M> members = Stream.of(memberSupplierFunction.apply(holdingClass)).filter(filterPredicate).collect(toList());
        if (holdingClass.equals(traverseToClass)) {
            return members;
        }
        Class<?> superclass = holdingClass.getSuperclass();
        if (superclass == null || superclass.equals(Object.class)) {
            return members;
        }
        return Stream.concat(
            getMembers(superclass, traverseToClass, memberSupplierFunction, filterPredicate).stream(),
            members.stream()
        ).collect(toList());
    }

    private static <T extends Member> Predicate<T> truePredicate() {
        return m -> true;
    }

    private static <T extends Member & AnnotatedElement, A extends Annotation> Predicate<T> annotatedPredicate(Class<A> annotation) {
        return m -> m.isAnnotationPresent(annotation);
    }
}
