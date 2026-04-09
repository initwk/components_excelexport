<template>
  <div id="app">
    <nav class="top-nav">
      <a :class="{ active: page === 'demo' }" @click="page = 'demo'">组件演示</a>
      <a :class="{ active: page === 'gen' }" @click="page = 'gen'">代码生成器</a>
      <a :class="{ active: page === 'gen3' }" @click="page = 'gen3'">代码生成器 V3</a>
    </nav>
    <keep-alive>
      <DemoPage v-if="page === 'demo'" />
      <GeneratorPage v-else-if="page === 'gen'" />
      <GeneratorPageV3 v-else />
    </keep-alive>
  </div>
</template>

<script>
import DemoPage from '@/pages/DemoPage.vue'
import GeneratorPage from '@/pages/GeneratorPage.vue'
import GeneratorPageV3 from '@/pages/GeneratorPageV3.vue'

export default {
  name: 'App',
  components: { DemoPage, GeneratorPage, GeneratorPageV3 },
  data() {
    return {
      page: 'gen3'
    }
  }
}
</script>

<style>
* { margin: 0; padding: 0; box-sizing: border-box; }
body { font-family: -apple-system, 'Microsoft YaHei', 'PingFang SC', sans-serif; background: #f0f2f5; color: #333; }
.top-nav {
  display: flex;
  gap: 0;
  background: #fff;
  border-bottom: 2px solid #e4e7ed;
  box-shadow: 0 1px 4px rgba(0,0,0,.04);
  position: sticky;
  top: 0;
  z-index: 100;
}
.top-nav a {
  padding: 12px 28px;
  font-size: 14px;
  font-weight: 500;
  color: #606266;
  cursor: pointer;
  border-bottom: 2px solid transparent;
  margin-bottom: -2px;
  transition: all .2s;
  text-decoration: none;
  user-select: none;
}
.top-nav a:hover { color: #409eff; }
.top-nav a.active {
  color: #409eff;
  border-bottom-color: #409eff;
  background: #f5f7fa;
}
.top-nav a.v3-tab.active {
  color: #6a11cb;
  border-bottom-color: #6a11cb;
  background: #f8f0ff;
}
</style>
