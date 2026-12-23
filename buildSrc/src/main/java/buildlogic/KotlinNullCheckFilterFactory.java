package buildlogic;

import org.pitest.bytecode.analysis.ClassTree;
import org.pitest.mutationtest.build.InterceptorParameters;
import org.pitest.mutationtest.build.InterceptorType;
import org.pitest.mutationtest.build.MutationInterceptor;
import org.pitest.mutationtest.build.MutationInterceptorFactory;
import org.pitest.mutationtest.engine.Mutater;
import org.pitest.mutationtest.engine.MutationDetails;
import org.pitest.plugin.Feature;

import java.util.Collection;
import java.util.List;

/**
 * Leaves out the mutations that remove a null check of the Kotlin compiler. PIT's own avoidCallsTo leaves out all mutations of a line with
 * such a check, also those of the code there.
 */
public class KotlinNullCheckFilterFactory implements MutationInterceptorFactory {
    @Override
    public MutationInterceptor createInterceptor(InterceptorParameters parameters) {
        return new Filter();
    }

    @Override
    public Feature provides() {
        return Feature.named("KOTLIN_NULL_CHECKS").withOnByDefault(true).withDescription(description());
    }

    @Override
    public String description() {
        return "Leaves out null checks of the Kotlin compiler";
    }

    private static final class Filter implements MutationInterceptor {
        @Override
        public InterceptorType type() {
            return InterceptorType.FILTER;
        }

        @Override
        public void begin(ClassTree clazz) {
        }

        @Override
        public Collection<MutationDetails> intercept(Collection<MutationDetails> mutations, Mutater mutater) {
            return mutations.stream().filter(mutation -> !isNullCheck(mutation)).toList();
        }

        private static boolean isNullCheck(MutationDetails mutation) {
            return mutation.getDescription().startsWith("removed call to kotlin/jvm/internal/Intrinsics::check");
        }

        @Override
        public void end() {
        }
    }
}
