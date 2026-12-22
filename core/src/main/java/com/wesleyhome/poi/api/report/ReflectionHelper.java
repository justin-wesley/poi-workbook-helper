package com.wesleyhome.poi.api.report;

import java.beans.Introspector;
import java.lang.annotation.Annotation;
import java.lang.reflect.*;
import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.function.Function;
import java.util.function.Predicate;
import java.util.stream.Stream;

import static java.util.stream.Collectors.*;

final class ReflectionHelper {

    /**
     * One member per property, in declaration order: inherited members before the class's own, fields before methods.
     * A subclass member replaces the inherited one, and a field wins over its getter.
     */
    public static <A extends Annotation, M extends Member & AnnotatedElement> List<M> getAnnotatedMembers(Class<?> annotatedClass, Class<A> annotationClass) {
        Predicate<Method> get = m -> m.getName().startsWith("get") || m.getReturnType().equals(Boolean.TYPE) && m.getName().startsWith("is");
        Map<String, M> fields = new LinkedHashMap<>();
        getFields(annotatedClass, null, annotatedPredicate(annotationClass)).forEach(f -> fields.put(f.getName(), (M) f));
        Map<String, M> getters = new LinkedHashMap<>();
        getMethods(annotatedClass, null, get.and(annotatedPredicate(annotationClass))).stream()
            // The accessor of a record component or field such as isActive has the same name as the field.
            .filter(m -> !fields.containsKey(getPropertyName(m)) && !fields.containsKey(m.getName()))
            .forEach(m -> getters.put(getPropertyName(m), (M) m));
        List<M> members = new ArrayList<>(fields.values());
        members.addAll(getters.values());
        return members;
    }

    public static String getPropertyName(Method getter) {
        return Introspector.decapitalize(getter.getName().substring(getter.getName().startsWith("is") ? 2 : 3));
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
