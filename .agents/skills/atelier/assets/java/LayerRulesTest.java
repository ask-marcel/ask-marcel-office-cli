package com.example.app.architecture;

import static com.tngtech.archunit.core.domain.JavaClass.Predicates.resideInAPackage;
import static com.tngtech.archunit.core.domain.properties.HasName.Predicates.nameMatching;
import static com.tngtech.archunit.lang.syntax.ArchRuleDefinition.classes;
import static com.tngtech.archunit.lang.syntax.ArchRuleDefinition.noClasses;
import static com.tngtech.archunit.library.Architectures.layeredArchitecture;

import com.tngtech.archunit.base.DescribedPredicate;
import com.tngtech.archunit.core.importer.ImportOption;
import com.tngtech.archunit.junit.AnalyzeClasses;
import com.tngtech.archunit.junit.ArchTest;
import com.tngtech.archunit.lang.ArchRule;

/**
 * The dependency rule as a test (hard rule 37; references/architecture.md, the dependency table).
 * Dependencies point inward: domain sees nothing else in the app, use-cases see the domain and
 * their own ports, infra and api implement or consume them, composition sees everything. Production
 * classes only; the test tree reaches for fakes by design. Every class sits in one of the five
 * layers, the domain depends on itself and the JDK alone, and infra sees the use-cases' ports and
 * no use-case. File IO stays at the edges (hard rule 20): domain and use-case classes depend on
 * nothing in java.nio.file and on no JDK class that opens a file by name; infra reads and writes
 * through java.nio.file.Files. Copy into src/test/java/<pkg>/architecture/ and rename the package
 * and the analysed root to your own.
 */
@AnalyzeClasses(packages = "com.example.app", importOptions = ImportOption.DoNotIncludeTests.class)
final class LayerRulesTest {

  @ArchTest
  static final ArchRule dependenciesPointInward =
      layeredArchitecture()
          .consideringOnlyDependenciesInLayers()
          .withOptionalLayers(true)
          .layer("domain")
          .definedBy("..domain..")
          .layer("usecases")
          .definedBy("..usecases..")
          .layer("infra")
          .definedBy("..infra..")
          .layer("api")
          .definedBy("..api..")
          .layer("composition")
          .definedBy("..composition..")
          .whereLayer("domain")
          .mayOnlyBeAccessedByLayers("usecases", "infra", "api", "composition")
          .whereLayer("usecases")
          .mayOnlyBeAccessedByLayers("infra", "api", "composition")
          .whereLayer("infra")
          .mayOnlyBeAccessedByLayers("composition")
          .whereLayer("api")
          .mayOnlyBeAccessedByLayers("composition")
          .whereLayer("composition")
          .mayNotBeAccessedByAnyLayer();

  /**
   * A class outside the five layers is invisible to every rule here, so a path through it hides.
   */
  @ArchTest
  static final ArchRule everyClassHasALayer =
      classes()
          .should()
          .resideInAnyPackage(
              "..domain..", "..usecases..", "..infra..", "..api..", "..composition..");

  @ArchTest
  static final ArchRule infraCallsNoUseCase =
      noClasses()
          .that()
          .resideInAPackage("..infra..")
          .should()
          .dependOnClassesThat(
              resideInAPackage("..usecases..")
                  .and(DescribedPredicate.not(resideInAPackage("..usecases..ports.."))))
          .allowEmptyShould(true);

  /** javax by name, the packages of java.base: javax.persistence or javax.inject is a framework. */
  @ArchTest
  static final ArchRule domainKnowsOnlyTheJdk =
      classes()
          .that()
          .resideInAPackage("..domain..")
          .should()
          .onlyDependOnClassesThat()
          .resideInAnyPackage(
              "..domain..",
              "java..",
              "javax.crypto..",
              "javax.net..",
              "javax.security.auth..",
              "javax.security.cert..")
          .allowEmptyShould(true);

  @ArchTest
  static final ArchRule useCasesKnowNoFrameworkBeyondTheCdiScope =
      noClasses()
          .that()
          .resideInAPackage("..usecases..")
          .should()
          .dependOnClassesThat()
          .resideInAnyPackage(
              "jakarta.ws.rs..",
              "jakarta.persistence..",
              "io.quarkus..",
              "org.hibernate..",
              "org.eclipse.microprofile..",
              "io.smallrye..",
              "io.vertx..")
          .allowEmptyShould(true);

  @ArchTest
  static final ArchRule fileIoStaysAtTheEdges =
      noClasses()
          .that()
          .resideInAnyPackage("..domain..", "..usecases..")
          .should()
          .dependOnClassesThat()
          .resideInAPackage("java.nio.file..")
          .allowEmptyShould(true);

  /**
   * The JDK classes that open a file by name. PrintWriter and PrintStream take a file name, as do
   * the four outside java.io; the wrappers and exceptions of java.io open nothing and pass.
   */
  @ArchTest
  static final ArchRule noFileOpenersInTheCore =
      noClasses()
          .that()
          .resideInAnyPackage("..domain..", "..usecases..")
          .should()
          .dependOnClassesThat(
              nameMatching(
                  "java\\.io\\.(File|File(In|Out)putStream|FileReader|FileWriter|RandomAccessFile"
                      + "|PrintWriter|PrintStream)"
                      + "|java\\.util\\.(Formatter|zip\\.ZipFile|jar\\.JarFile"
                      + "|logging\\.FileHandler)"))
          .allowEmptyShould(true);
}
