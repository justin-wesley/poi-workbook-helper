package com.wesleyhome.poi.api.report;

import java.lang.reflect.InvocationTargetException;
import java.lang.reflect.Method;
import java.util.function.Function;

public class MethodColumnConfiguration<T> extends AbstractAnnotatedColumnConfiguration<T, Method> {

    public MethodColumnConfiguration(Method annotatedElement, ReportConfiguration<T> reportConfiguration) {
        super(annotatedElement, reportConfiguration);
    }

    @Override
    protected Function<T, Object> getAccessor(Method annotatedElement) {
        annotatedElement.setAccessible(true);
        return objectValue -> {
            try {
                return annotatedElement.invoke(objectValue);
            } catch (IllegalAccessException | InvocationTargetException e) {
                throw new RuntimeException(e);
            }
        };
    }

    @Override
    protected Function<Method, String> getPropertyNameFunction() {
        return ReflectionHelper::getPropertyName;
    }
}
