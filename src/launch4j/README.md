# Ejecutables con Launch4j

Este módulo crea dos ejecutables desde las clases disponibles en `../main/java`:

- `Buscaminas.exe`: ventana Swing, punto de entrada `group.buscaminas.Buscaminas`.
- `NewMain.exe`: programa de consola, punto de entrada `group.buscaminas.NewMain`.

Desde la carpeta `src`, ejecutar:

```powershell
mvn -f launch4j\pom.xml '-Dmaven.test.skip=true' package
```

Los artefactos de compilación se escriben en `../target-launch4j`. Las copias de entrega están en `entrega`. El lanzador busca Java 8 o superior mediante `%JAVA_HOME%` y `%PATH%`; la JVM no se incluye en los `.exe`.

La memoria de la práctica está en `entrega/Memoria_Launch4j.docx`.

El guion breve para grabar la demostración está en `entrega/Guion_video.md`.
