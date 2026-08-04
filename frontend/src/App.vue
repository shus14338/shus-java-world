<script setup lang="ts">
import { ref } from 'vue'

const showJavaCourse = ref(false)
const startLearning = () => document.querySelector('#courses')?.scrollIntoView({ behavior: 'smooth' })
</script>

<template>
  <main>
    <nav class="nav shell"><div class="brand"><span class="brand-mark">S</span><span>Shus World</span></div><a href="#courses">学习课程</a></nav>
    <section class="hero shell"><div class="hero-copy"><p class="eyebrow">WELCOME TO YOUR CODING JOURNEY</p><h1>把每一次学习，<br /><em>变成真正的成长。</em></h1><p class="intro">从 Java 开始，循序渐进地学习编程基础、面向对象和项目开发。</p><button class="primary-button" @click="startLearning">开始学习<span>→</span></button></div><div class="hero-art"><div class="sun"></div><div class="card card-back"></div><div class="code-card"><span class="dots">● ● ●</span><code>public class<br /><b>Learning</b> {<br />&nbsp;&nbsp;keepGoing();<br />}</code></div><div class="spark">✦</div></div></section>
    <section id="courses" class="courses shell"><div class="section-heading"><div><p class="eyebrow">CHOOSE YOUR PATH</p><h2>学习课程</h2></div><span class="course-count">01 / 01</span></div><button class="course-card" @click="showJavaCourse = !showJavaCourse"><span class="course-icon">☕</span><span class="course-info"><strong>Java</strong><small>从基础语法到面向对象</small></span><span class="arrow">→</span></button><div v-if="showJavaCourse" class="java-course"><div class="course-topline"><div><p class="eyebrow">JAVA LEARNING PATH</p><h3>Java 学习路线</h3></div><button class="close-button" @click.stop="showJavaCourse = false">收起</button></div><div class="module-list"><div class="module"><span>01</span><div><strong>Java 开发入门</strong><small>认识 Java、JDK、JRE、JVM 和第一个程序</small></div><b>开始</b></div><div class="module"><span>02</span><div><strong>Java 编程基础</strong><small>变量、数据类型、运算符、条件和循环</small></div><b>未开始</b></div><div class="module"><span>03</span><div><strong>面向对象</strong><small>类、对象、封装、继承和多态</small></div><b>未开始</b></div><div class="module"><span>04</span><div><strong>常用能力</strong><small>字符串、集合、异常和文件操作</small></div><b>未开始</b></div></div></div></section>
    <footer class="shell">SHUS WORLD <span>·</span> LEARN WITH CURIOSITY</footer>
  </main>
</template>
