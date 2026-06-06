<template>
  <div>
    <el-page-header @back="$router.back()" title="学生名单与成绩录入" />

    <div class="toolbar">
      <el-button type="primary" @click="showFillDialog('regular_score')">
        <el-icon><Edit /></el-icon> 批量填充平时成绩
      </el-button>
      <el-button type="primary" @click="showFillDialog('midterm_score')">
        <el-icon><Edit /></el-icon> 批量填充期中成绩
      </el-button>
      <el-button type="primary" @click="showFillDialog('final_score')">
        <el-icon><Edit /></el-icon> 批量填充期末成绩
      </el-button>
      <el-button type="success" @click="showPasteDialog">
        <el-icon><Document /></el-icon> Excel粘贴导入
      </el-button>
      <el-button type="warning" @click="resetChanges">
        <el-icon><RefreshLeft /></el-icon> 重置修改
      </el-button>
      <el-button type="danger" @click="saveAll" :loading="saving">
        <el-icon><Check /></el-icon> 保存全部
      </el-button>
    </div>

    <el-alert
      v-if="hasChanges"
      type="info"
      :closable="false"
      show-icon
      title="已有未保存的修改，请点击右上角【保存全部】提交"
      style="margin: 12px 0"
    />

    <el-table
      ref="tableRef"
      :data="gradeRows"
      style="margin-top: 12px"
      border
      stripe
      @paste.native="handleTablePaste"
      :row-class-name="tableRowClassName"
    >
      <el-table-column type="index" label="序号" width="60" align="center" />
      <el-table-column prop="student_id" label="学号" width="120" />
      <el-table-column prop="real_name" label="姓名" width="100" />
      <el-table-column label="平时成绩" width="140">
        <template #header>
          <div class="col-header">
            <span>平时成绩</span>
            <el-button size="small" link type="primary" @click.stop="showFillDialog('regular_score')">
              <el-icon><MagicStick /></el-icon> 一键填充
            </el-button>
          </div>
        </template>
        <template #default="scope">
          <el-input-number
            v-model="scope.row.regular_score"
            :min="-999"
            :max="999"
            :controls="false"
            size="small"
            :class="getScoreClass(scope.row.regular_score)"
            @change="onScoreChange(scope.row)"
          />
        </template>
      </el-table-column>
      <el-table-column label="期中成绩" width="140">
        <template #header>
          <div class="col-header">
            <span>期中成绩</span>
            <el-button size="small" link type="primary" @click.stop="showFillDialog('midterm_score')">
              <el-icon><MagicStick /></el-icon> 一键填充
            </el-button>
          </div>
        </template>
        <template #default="scope">
          <el-input-number
            v-model="scope.row.midterm_score"
            :min="-999"
            :max="999"
            :controls="false"
            size="small"
            :class="getScoreClass(scope.row.midterm_score)"
            @change="onScoreChange(scope.row)"
          />
        </template>
      </el-table-column>
      <el-table-column label="期末成绩" width="140">
        <template #header>
          <div class="col-header">
            <span>期末成绩</span>
            <el-button size="small" link type="primary" @click.stop="showFillDialog('final_score')">
              <el-icon><MagicStick /></el-icon> 一键填充
            </el-button>
          </div>
        </template>
        <template #default="scope">
          <el-input-number
            v-model="scope.row.final_score"
            :min="-999"
            :max="999"
            :controls="false"
            size="small"
            :class="getScoreClass(scope.row.final_score)"
            @change="onScoreChange(scope.row)"
          />
        </template>
      </el-table-column>
      <el-table-column label="总评" width="100" align="center">
        <template #default="scope">
          <span :class="getScoreClass(scope.row.total_score)">{{ scope.row.total_score ?? '-' }}</span>
        </template>
      </el-table-column>
      <el-table-column label="状态" width="80" align="center">
        <template #default="scope">
          <el-tag v-if="scope.row._dirty" type="warning" size="small">已修改</el-tag>
          <el-tag v-else type="info" size="small">未改</el-tag>
        </template>
      </el-table-column>
    </el-table>

    <el-dialog v-model="fillDialogVisible" :title="`批量填充${fillFieldLabel}`" width="400px">
      <el-form :model="fillForm" label-width="100px">
        <el-form-item label="填充分值">
          <el-input-number v-model="fillForm.value" :min="0" :max="100" :precision="2" />
        </el-form-item>
        <el-form-item label="填充范围">
          <el-radio-group v-model="fillForm.scope">
            <el-radio value="all">所有学生</el-radio>
            <el-radio value="empty">仅空白单元格</el-radio>
          </el-radio-group>
        </el-form-item>
      </el-form>
      <template #footer>
        <el-button @click="fillDialogVisible = false">取消</el-button>
        <el-button type="primary" @click="doFill">确认填充</el-button>
      </template>
    </el-dialog>

    <el-dialog v-model="pasteDialogVisible" title="Excel粘贴导入" width="600px">
      <el-alert
        type="info"
        :closable="false"
        show-icon
        title="请从Excel复制数据后粘贴到下方文本框。支持的列顺序：学号、平时成绩、期中成绩、期末成绩（用制表符或逗号分隔，每行一个学生）"
        style="margin-bottom: 12px"
      />
      <el-input
        v-model="pasteText"
        type="textarea"
        :rows="10"
        placeholder="示例：&#10;2023001&#9;85&#9;90&#9;88&#10;2023002&#9;78&#9;82&#9;80"
      />
      <div v-if="parsePreview.length > 0" class="paste-preview">
        <div class="preview-title">解析预览（{{ parsePreview.length }} 行）：</div>
        <el-table :data="parsePreview.slice(0, 5)" size="small" border>
          <el-table-column prop="student_id" label="学号" width="120" />
          <el-table-column prop="regular_score" label="平时" width="80" />
          <el-table-column prop="midterm_score" label="期中" width="80" />
          <el-table-column prop="final_score" label="期末" width="80" />
        </el-table>
        <div v-if="parsePreview.length > 5" class="more-tip">... 共 {{ parsePreview.length }} 行</div>
      </div>
      <div v-if="parseErrors.length > 0" class="parse-errors">
        <el-alert type="error" :closable="false" show-icon :title="`解析时遇到 ${parseErrors.length} 条问题`">
          <ul><li v-for="(e, i) in parseErrors.slice(0, 5)" :key="i">{{ e }}</li></ul>
        </el-alert>
      </div>
      <template #footer>
        <el-button @click="pasteDialogVisible = false">取消</el-button>
        <el-button type="primary" :disabled="parsePreview.length === 0" @click="applyPaste">
          应用导入（{{ parsePreview.length }} 条）
        </el-button>
      </template>
    </el-dialog>

    <el-dialog v-model="confirmDialogVisible" title="确认异常成绩保存" width="560px">
      <el-alert type="warning" :closable="false" show-icon title="检测到以下成绩超出 0-100 的合理范围，请确认：" />
      <el-table :data="abnormalScores" size="small" border style="margin-top: 12px" max-height="320">
        <el-table-column prop="real_name" label="姓名" width="100" />
        <el-table-column prop="student_id" label="学号" width="120" />
        <el-table-column prop="field" label="字段" width="100" />
        <el-table-column prop="value" label="当前值" width="100">
          <template #default="scope">
            <span style="color: #f56c6c; font-weight: bold">{{ scope.row.value }}</span>
          </template>
        </el-table-column>
      </el-table>
      <div style="margin-top: 12px; color: #909399; font-size: 13px">
        点击【确认保存】将忽略范围限制并提交；点击【返回修改】可继续编辑。
      </div>
      <template #footer>
        <el-button @click="confirmDialogVisible = false">返回修改</el-button>
        <el-button type="danger" @click="forceSave">确认保存（{{ abnormalScores.length }} 条异常）</el-button>
      </template>
    </el-dialog>
  </div>
</template>

<script setup>
import { ref, computed, onMounted, watch } from 'vue'
import { useRoute } from 'vue-router'
import request from '../../api/request'
import { ElMessage, ElMessageBox } from 'element-plus'
import { Edit, Document, RefreshLeft, Check, MagicStick } from '@element-plus/icons-vue'

const route = useRoute()
const courseId = route.params.id
const tableRef = ref(null)
const saving = ref(false)

const students = ref([])
const gradeRows = ref([])
const originalSnap = ref({})

const fillDialogVisible = ref(false)
const fillField = ref('regular_score')
const fillForm = ref({ value: 0, scope: 'all' })

const pasteDialogVisible = ref(false)
const pasteText = ref('')
const parsePreview = ref([])
const parseErrors = ref([])

const confirmDialogVisible = ref(false)
const abnormalScores = ref([])
const pendingSaveData = ref(null)

const fieldLabelMap = {
  regular_score: '平时成绩',
  midterm_score: '期中成绩',
  final_score: '期末成绩'
}
const fillFieldLabel = computed(() => fieldLabelMap[fillField.value])

const hasChanges = computed(() => gradeRows.value.some(r => r._dirty))

const tableRowClassName = ({ row }) => row._dirty ? 'row-dirty' : ''

const loadData = async () => {
  students.value = await request.get(`/teacher/courses/${courseId}/students`)
  const grades = await request.get(`/grades/course/${courseId}`)
  const gradeMap = {}
  grades.forEach(g => { gradeMap[g.student_id] = g })
  gradeRows.value = students.value.map(s => {
    const g = gradeMap[s.id] || {}
    const row = {
      _id: s.id,
      _dirty: false,
      id: s.id,
      student_id: s.student_id,
      real_name: s.real_name,
      regular_score: g.regular_score != null ? Number(g.regular_score) : null,
      midterm_score: g.midterm_score != null ? Number(g.midterm_score) : null,
      final_score: g.final_score != null ? Number(g.final_score) : null,
      total_score: g.total_score != null ? Number(g.total_score) : null
    }
    originalSnap.value[s.id] = JSON.stringify({
      regular_score: row.regular_score,
      midterm_score: row.midterm_score,
      final_score: row.final_score
    })
    return row
  })
}

const recalcTotal = (row) => {
  const arr = [row.regular_score, row.midterm_score, row.final_score].filter(v => v != null && v !== '')
  if (arr.length === 0) { row.total_score = null; return }
  const sum = arr.reduce((a, b) => a + Number(b), 0)
  row.total_score = Math.round((sum / arr.length) * 100) / 100
}

const checkDirty = (row) => {
  const cur = JSON.stringify({
    regular_score: row.regular_score,
    midterm_score: row.midterm_score,
    final_score: row.final_score
  })
  row._dirty = cur !== originalSnap.value[row._id]
}

const onScoreChange = (row) => {
  recalcTotal(row)
  checkDirty(row)
}

const resetChanges = () => {
  gradeRows.value.forEach(r => {
    const orig = JSON.parse(originalSnap.value[r._id])
    r.regular_score = orig.regular_score
    r.midterm_score = orig.midterm_score
    r.final_score = orig.final_score
    recalcTotal(r)
    r._dirty = false
  })
  ElMessage.info('已重置所有未保存的修改')
}

const getScoreClass = (v) => {
  if (v == null || v === '') return ''
  const n = Number(v)
  if (isNaN(n)) return ''
  if (n < 0 || n > 100) return 'score-abnormal'
  if (n < 60) return 'score-low'
  return ''
}

const showFillDialog = (field) => {
  fillField.value = field
  fillForm.value = { value: 0, scope: 'all' }
  fillDialogVisible.value = true
}

const doFill = () => {
  const val = fillForm.value.value
  const scope = fillForm.value.scope
  let count = 0
  gradeRows.value.forEach(r => {
    if (scope === 'empty') {
      if (r[fillField.value] == null || r[fillField.value] === '') {
        r[fillField.value] = val
        count++
      }
    } else {
      r[fillField.value] = val
      count++
    }
    recalcTotal(r)
    checkDirty(r)
  })
  fillDialogVisible.value = false
  ElMessage.success(`已填充 ${count} 个${fieldLabelMap[fillField.value]}`)
}

const showPasteDialog = () => {
  pasteText.value = ''
  parsePreview.value = []
  parseErrors.value = []
  pasteDialogVisible.value = true
}

const parsePasteText = () => {
  parsePreview.value = []
  parseErrors.value = []
  if (!pasteText.value.trim()) return
  const lines = pasteText.value.trim().split(/\r?\n/)
  const idToRow = {}
  gradeRows.value.forEach(r => { idToRow[r.student_id] = r })
  lines.forEach((line, idx) => {
    const parts = line.split(/\t|,|，/).map(s => s.trim())
    if (parts.length < 2) {
      if (line.trim()) parseErrors.value.push(`第${idx + 1}行格式错误：数据列不足`)
      return
    }
    const sid = parts[0]
    if (!idToRow[sid]) {
      parseErrors.value.push(`第${idx + 1}行：学号【${sid}】不在当前名单中`)
      return
    }
    const item = {
      student_id: sid,
      real_name: idToRow[sid].real_name,
      regular_score: parseScore(parts[1]),
      midterm_score: parseScore(parts[2]),
      final_score: parseScore(parts[3])
    }
    parsePreview.value.push(item)
  })
}

const parseScore = (s) => {
  if (s == null || s === '') return null
  const n = Number(s)
  return isNaN(n) ? null : n
}

const applyPaste = () => {
  if (parsePreview.value.length === 0) return
  const idToRow = {}
  gradeRows.value.forEach(r => { idToRow[r.student_id] = r })
  let applied = 0
  parsePreview.value.forEach(item => {
    const row = idToRow[item.student_id]
    if (!row) return
    let changed = false
    if (item.regular_score != null) { row.regular_score = item.regular_score; changed = true }
    if (item.midterm_score != null) { row.midterm_score = item.midterm_score; changed = true }
    if (item.final_score != null) { row.final_score = item.final_score; changed = true }
    if (changed) {
      recalcTotal(row)
      checkDirty(row)
      applied++
    }
  })
  pasteDialogVisible.value = false
  ElMessage.success(`已导入 ${applied} 条成绩`)
}

const handleTablePaste = (e) => {
  e.preventDefault()
  const text = (e.clipboardData || window.clipboardData).getData('text')
  if (!text) return
  pasteText.value = text
  parsePasteText()
  if (parsePreview.value.length > 0) {
    applyPaste()
  } else {
    ElMessage.warning('粘贴数据未能解析，请使用弹窗导入')
    pasteDialogVisible.value = true
  }
}

const collectAbnormal = () => {
  const list = []
  gradeRows.value.forEach(r => {
    ['regular_score', 'midterm_score', 'final_score'].forEach(f => {
      const v = r[f]
      if (v != null && v !== '' && !isNaN(Number(v))) {
        const n = Number(v)
        if (n < 0 || n > 100) {
          list.push({
            student_id: r.student_id,
            real_name: r.real_name,
            field: fieldLabelMap[f],
            value: n
          })
        }
      }
    })
  })
  return list
}

const buildPayload = () => {
  const items = gradeRows.value
    .filter(r => r._dirty)
    .map(r => ({
      student_id: r.id,
      regular_score: r.regular_score,
      midterm_score: r.midterm_score,
      final_score: r.final_score
    }))
  return { course_id: Number(courseId), items }
}

const saveAll = async () => {
  const dirty = gradeRows.value.filter(r => r._dirty)
  if (dirty.length === 0) {
    ElMessage.info('没有需要保存的修改')
    return
  }
  const abnormal = collectAbnormal()
  const payload = buildPayload()
  if (abnormal.length > 0) {
    abnormalScores.value = abnormal
    pendingSaveData.value = payload
    confirmDialogVisible.value = true
    return
  }
  await doSave(payload, false)
}

const forceSave = async () => {
  if (!pendingSaveData.value) return
  confirmDialogVisible.value = false
  await doSave(pendingSaveData.value, true)
}

const doSave = async (payload, force) => {
  saving.value = true
  try {
    const res = await request.post('/grades/batch', { ...payload, force_save: force })
    if (res.warnings && res.warnings.length > 0 && !force) {
      await ElMessageBox.alert(
        `保存校验失败：\n${res.warnings.slice(0, 10).join('\n')}${res.warnings.length > 10 ? `\n...还有 ${res.warnings.length - 10} 条` : ''}`,
        '存在异常数据',
        { type: 'warning', confirmButtonText: '知道了' }
      )
      return
    }
    if (res.success > 0) {
      ElMessage.success(`成功保存 ${res.success} 条${res.failed > 0 ? `，失败 ${res.failed} 条` : ''}`)
      await loadData()
    } else {
      ElMessage.warning(`未成功保存任何数据${res.warnings?.length ? `：${res.warnings[0]}` : ''}`)
    }
  } finally {
    saving.value = false
    pendingSaveData.value = null
  }
}

onMounted(loadData)

watch(pasteText, parsePasteText)
</script>

<style scoped>
.toolbar {
  margin-top: 16px;
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  align-items: center;
}

.col-header {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 4px;
}

.score-abnormal :deep(.el-input__wrapper) {
  box-shadow: 0 0 0 1px #f56c6c inset !important;
  background-color: #fef0f0 !important;
}
.score-abnormal {
  color: #f56c6c !important;
  font-weight: bold;
}
.score-low {
  color: #e6a23c;
}

:deep(.row-dirty) {
  background-color: #fdf6ec !important;
}

.paste-preview {
  margin-top: 12px;
}
.preview-title {
  margin-bottom: 6px;
  font-size: 13px;
  color: #606266;
}
.more-tip {
  margin-top: 4px;
  font-size: 12px;
  color: #909399;
}
.parse-errors {
  margin-top: 12px;
}
.parse-errors ul {
  padding-left: 18px;
  margin: 6px 0 0;
}
.parse-errors li {
  font-size: 12px;
}
</style>
