import groovy.json.JsonSlurper
import org.jetbrains.kotlin.gradle.dsl.JvmTarget

plugins {
    id("com.android.application")
    id("org.jetbrains.kotlin.android")
}

// "later" makes the same app with a higher number, with which the tests see the app update itself.
val version = if (hasProperty("later")) "99.0.0" else (JsonSlurper().parse(file("../../package.json")) as Map<*, *>)["version"] as String

android {
    namespace = "app.daftar.office"
    compileSdk = 35

    defaultConfig {
        applicationId = "app.daftar.office.trial" // the finished app will be another one, with a key of its own
        minSdk = 26
        targetSdk = 35
        versionName = version
        versionCode = version.split('.').fold(0) { code, part -> code * 100 + part.toInt() }
        testInstrumentationRunner = "androidx.test.runner.AndroidJUnitRunner"
    }

    // With this key a phone takes an APK for a new version of the app, so it is not among the source that everyone gets. Who builds
    // the app from there makes one: keytool -genkeypair -keystore android/trial.keystore -alias trial -keyalg RSA -validity 10000 -storepass daftar-trial
    signingConfigs.create("trial") {
        storeFile = file("../trial.keystore")
        storePassword = "daftar-trial"
        keyAlias = "trial"
        keyPassword = "daftar-trial"
    }
    buildTypes.named("release") { signingConfig = signingConfigs["trial"] }
    testBuildType = "release" // the tests run in the same app that people get

    // The pages, put together by scripts/build-web.mjs, but not the pretend phone that is for browsers.
    sourceSets["main"].assets.srcDir("../../build/www")
    androidResources.ignoreAssetsPatterns += "platform-browser.js"
    sourceSets["androidTest"].assets.srcDirs("../../tests/fixtures", "../../tests/support")

    compileOptions {
        sourceCompatibility = JavaVersion.VERSION_17
        targetCompatibility = JavaVersion.VERSION_17
    }
}

kotlin.compilerOptions.jvmTarget = JvmTarget.JVM_17

dependencies {
    testImplementation("junit:junit:4.13.2")
    androidTestImplementation("junit:junit:4.13.2")
    androidTestImplementation("androidx.test:runner:1.7.0")
}
