plugins {
    id("com.android.application")
    id("org.jetbrains.kotlin.android")
    id("dev.flutter.flutter-gradle-plugin")
}

android {
    namespace = "com.example.siga"
    compileSdk = 36
    ndkVersion = "27.0.12077973"

    // ✅ CORRETO: isCoreLibraryDesugaringEnabled DENTRO de compileOptions (com "is" no início)
    compileOptions {
        isCoreLibraryDesugaringEnabled = true  // ⚠️ "is" é OBRIGATÓRIO no Kotlin DSL
        sourceCompatibility = JavaVersion.VERSION_1_8
        targetCompatibility = JavaVersion.VERSION_1_8
    }

    kotlinOptions {
        jvmTarget = "1.8"
    }

    defaultConfig {
        applicationId = "com.example.siga"
        minSdk = 24
        targetSdk = flutter.targetSdkVersion
        versionCode = flutter.versionCode
        versionName = flutter.versionName
    }

    buildTypes {
        release {
            signingConfig = signingConfigs.getByName("debug")
        }
    }
}

flutter {
    source = "../.."
}

dependencies {
    // ✅ Dependência obrigatória para ativar o desugaring
    coreLibraryDesugaring("com.android.tools:desugar_jdk_libs:2.1.4")
}