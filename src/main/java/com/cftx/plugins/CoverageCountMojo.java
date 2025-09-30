package com.cftx.plugins;


import org.apache.maven.plugin.AbstractMojo;
import org.apache.maven.plugin.MojoExecutionException;
import org.apache.maven.plugins.annotations.Mojo;
import org.apache.maven.plugins.annotations.Parameter;
import org.apache.maven.project.MavenProject;

import java.util.List;

@Mojo(name = "coverage-count") // 这里指定插件的指令名
public class CoverageCountMojo extends AbstractMojo {

    @Parameter(defaultValue = "${project}", readonly = true, required = true)
    private MavenProject project; // 当前模块的 MavenProject 会注入进来

    @Override
    public void execute() throws MojoExecutionException {
        if (project == null) {
            getLog().error("无法获取 Maven 项目信息！");
            throw new MojoExecutionException("Maven Project is null");
        }
        // 主动去 project properties 里取
        String sonarCoverageExclusions = project.getProperties().getProperty("sonar.coverage.exclusions");
        if (sonarCoverageExclusions == null) {
            getLog().error("无法获取 sonar.coverage.exclusions 信息！");
            throw new MojoExecutionException("sonar.coverage.exclusions is null");
        }

        // 当前模块信息
        String baseDir = project.getBasedir().getAbsolutePath();
        String artifactId = project.getArtifactId();

        getLog().info("📁 当前模块路径: " + baseDir);
        getLog().info("📦 当前模块 artifactId: " + artifactId);
        getLog().info("sonarCoverageExclusions: " + sonarCoverageExclusions);

        // 当前模块的子模块
        List<String> modules = project.getModules();
        CoverageTracker coverageTracker = new CoverageTracker(baseDir,modules,sonarCoverageExclusions);
        if (modules != null && !modules.isEmpty()) {
            getLog().info("🧩 子模块列表:");
            for (String module : modules) {
                getLog().info("- " + module);
            }
            coverageTracker.buildExclusionMatchers(sonarCoverageExclusions);
            coverageTracker.coverageCount();
        } else {
            getLog().info("❗ 当前模块没有子模块");
        }

    }
}

