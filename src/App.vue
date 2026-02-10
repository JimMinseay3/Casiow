<script setup lang="ts">
import { ref, onMounted, computed } from "vue";
import { invoke } from "@tauri-apps/api/tauri";
import { open } from "@tauri-apps/api/dialog";
import draggable from "vuedraggable";

// Interfaces matching Rust structs
interface EmailConfig {
  smtp_server: string;
  smtp_port: number;
  sender: string;
  password: string;
  sender_name: string;
}

interface EmailAccount {
  smtp_server: string;
  smtp_port: number;
  sender: string;
  password: string;
  sender_name: string;
}

interface Recipient {
  email: string;
  title: string;
  content: string;
  last_used?: string;
  group_name?: string;
  name?: string;
}

interface ContactGroup {
  name: string;
  recipients: Recipient[];
}

interface RecipientData {
  groups: ContactGroup[];
}

interface SendTask {
  id: string;
  recipient: Recipient;
  attachments: string[];
  status: string;
  error: string | null;
  start_time: string | null;
  end_time: string | null;
}

// State
const tasks = ref<SendTask[]>([]);
const expandedTasks = ref<Set<string>>(new Set());
const notifiedTasks = ref<Set<string>>(new Set());

const toggleTaskExpansion = (taskId: string) => {
  if (expandedTasks.value.has(taskId)) {
    expandedTasks.value.delete(taskId);
  } else {
    expandedTasks.value.add(taskId);
  }
};

const isTaskExpanded = (taskId: string) => expandedTasks.value.has(taskId);

// Use browser notification or a custom toast
const showNotification = (title: string, body: string) => {
  if ("Notification" in window) {
    if (Notification.permission === "granted") {
      new Notification(title, { body });
    } else if (Notification.permission !== "denied") {
      Notification.requestPermission().then(permission => {
        if (permission === "granted") {
          new Notification(title, { body });
        }
      });
    }
  }
};

const updateTasks = async () => {
  try {
    const newTasks = await invoke("get_tasks") as SendTask[];
    
    // Check for newly completed or failed tasks to show notifications
    newTasks.forEach(task => {
      if ((task.status === 'completed' || task.status === 'failed') && !notifiedTasks.value.has(task.id)) {
        const statusText = task.status === 'completed' ? '发送成功' : '发送失败';
        showNotification(`邮件任务${statusText}`, `收件人: ${task.recipient.email}\n主题: ${task.recipient.title}`);
        notifiedTasks.value.add(task.id);
      }
    });

    tasks.value = newTasks;
  } catch (e) {
    console.error("Failed to get tasks:", e);
  }
};

const openLogFile = async (startTime: string | null) => {
  if (!startTime) return;
  try {
    // Extract date YYYYMMDD from YYYY-MM-DD HH:MM:SS
    const date = startTime.split(' ')[0].replace(/-/g, '');
    await invoke("open_log_file", { date });
  } catch (e) {
    console.error("Failed to open log file:", e);
    alert(e);
  }
};

const accounts = ref<Record<string, EmailAccount>>({});
const sortedAccountKeys = computed(() => {
  const keys = Object.keys(accounts.value);
  return keys.sort((a, b) => {
    if (a === "hualiang") return -1;
    if (b === "hualiang") return 1;
    return a.localeCompare(b);
  });
});
const recipientData = ref<RecipientData>({ groups: [] });
const selectedAccountKey = ref("");
const selectedGroup = ref("");

const activeTab = ref("compose"); // compose, tasks, settings
const config = ref<EmailConfig>({
  smtp_server: "",
  smtp_port: 465,
  sender: "",
  password: "",
  sender_name: "",
});

const recipient = ref<Recipient>({
    email: "",
    title: "",
    content: "",
  });
  const selectedRecipients = ref<Recipient[]>([]);

  const emailSubject = ref("");
  const emailContent = ref("");
const attachments = ref<string[]>([]);

// Data structure for draggable groups
interface GroupItem {
  name: string;
  recipients: Recipient[];
  collapsed?: boolean;
}
const groupList = ref<GroupItem[]>([]);

// Context Menu State
const contextMenu = ref({
  show: false,
  x: 0,
  y: 0,
  targetContact: null as any,
  targetGroup: null as any,
  showSubMenu: '' as 'move' | 'copy' | ''
});

// Edit Modal States
const editGroupModal = ref({
  show: false,
  oldName: "",
  newName: "",
});

const editContactModal = ref({
  show: false,
  contact: { title: "", email: "", content: "" } as Recipient,
  originalEmail: "",
  group: null as GroupItem | null,
});

const allCollapsed = computed(() => groupList.value.every(g => g.collapsed));

function expandAll() {
  groupList.value.forEach(g => g.collapsed = false);
}

function collapseAll() {
  groupList.value.forEach(g => g.collapsed = true);
}

function addGroup() {
  const name = prompt('请输入新分组名称:');
  if (name && name.trim()) {
    if (groupList.value.some(g => g.name === name)) {
      alert('分组名称已存在');
      return;
    }
    const newGroup = {
      name: name.trim(),
      recipients: [],
      collapsed: false
    };
    // 插入到“未分组”之前
    const unassignedIndex = groupList.value.findIndex(g => g.name === '未分组');
    if (unassignedIndex !== -1) {
      groupList.value.splice(unassignedIndex, 0, newGroup);
    } else {
      groupList.value.push(newGroup);
    }
    saveData();
  }
}

function addContact() {
    const title = prompt('请输入联系人姓名/标题:');
    if (!title) return;
    const email = prompt('请输入联系人邮箱:');
    if (!email) return;

    const newContact = {
      title: title.trim(),
      email: email.trim(),
      content: '', // 保持联系人对象的 content 为空
    };

    // 默认添加到“未分组”，如果没有则创建
    let unassignedGroup = groupList.value.find(g => g.name === '未分组');
    if (!unassignedGroup) {
      unassignedGroup = {
        name: '未分组',
        recipients: [],
        collapsed: false
      };
      groupList.value.push(unassignedGroup);
    }
    
    unassignedGroup.recipients.push(newContact);
    unassignedGroup.collapsed = false;
    saveData();
  }

  // Context Menu Functions
  function handleContextMenu(e: MouseEvent, contact: any, group: any) {
    e.preventDefault();
    contextMenu.value = {
      show: true,
      x: e.clientX,
      y: e.clientY,
      targetContact: contact,
      targetGroup: group,
      showSubMenu: ''
    };
    
    // 点击其他地方关闭菜单
    const closeMenu = () => {
      contextMenu.value.show = false;
      document.removeEventListener('click', closeMenu);
    };
    document.addEventListener('click', closeMenu);
  }

  function moveContact(toGroup: any) {
    if (!contextMenu.value.targetContact || !contextMenu.value.targetGroup) return;
    
    // 从原分组移除
    const fromGroup = contextMenu.value.targetGroup;
    const index = fromGroup.recipients.findIndex((r: any) => r.email === contextMenu.value.targetContact.email);
    if (index !== -1) {
      fromGroup.recipients.splice(index, 1);
    }
    
    // 添加到新分组
    toGroup.recipients.push({ ...contextMenu.value.targetContact });
    toGroup.collapsed = false;
    contextMenu.value.show = false;
    saveData();
  }

  function copyContact(toGroup: any) {
    if (!contextMenu.value.targetContact) return;
    
    // 检查是否已存在
    if (toGroup.recipients.some((r: any) => r.email === contextMenu.value.targetContact.email)) {
      alert('该联系人已在目标分组中');
      return;
    }
    
    toGroup.recipients.push({ ...contextMenu.value.targetContact });
    toGroup.collapsed = false;
    contextMenu.value.show = false;
    saveData();
  }

  function deleteContact() {
    if (!contextMenu.value.targetContact || !contextMenu.value.targetGroup) return;
    
    if (confirm(`确定要删除联系人 ${contextMenu.value.targetContact.title} 吗？`)) {
      const group = contextMenu.value.targetGroup;
      const index = group.recipients.findIndex((r: any) => r.email === contextMenu.value.targetContact.email);
      if (index !== -1) {
        group.recipients.splice(index, 1);
        saveData();
      }
    }
    contextMenu.value.show = false;
  }

  // Edit Logic
  function openEditGroupModal(group: GroupItem) {
    editGroupModal.value = {
      show: true,
      oldName: group.name,
      newName: group.name,
    };
  }

  function updateGroupName() {
    const { oldName, newName } = editGroupModal.value;
    if (!newName.trim()) {
      alert("分组名称不能为空");
      return;
    }
    if (oldName === newName) {
      editGroupModal.value.show = false;
      return;
    }
    if (groupList.value.some(g => g.name === newName && g.name !== oldName)) {
      alert("分组名称已存在");
      return;
    }

    const group = groupList.value.find(g => g.name === oldName);
    if (group) {
      group.name = newName.trim();
      saveData();
    }
    editGroupModal.value.show = false;
  }

  function openEditContactModal(contact: Recipient, group: GroupItem) {
    editContactModal.value = {
      show: true,
      contact: { ...contact },
      originalEmail: contact.email,
      group: group,
    };
  }

  function updateContact() {
    const { contact, originalEmail, group } = editContactModal.value;
    if (!contact.title.trim() || !contact.email.trim()) {
      alert("名称和邮箱不能为空");
      return;
    }

    if (group) {
      const index = group.recipients.findIndex(r => r.email === originalEmail);
      if (index !== -1) {
        group.recipients[index] = { ...contact };
        saveData();
      }
    }
    editContactModal.value.show = false;
  }

  async function addAttachments() {
  try {
    const selected = await open({
      multiple: true,
      title: "Select Attachments",
    });
    
    if (selected === null) return;
    
    const newFiles = Array.isArray(selected) ? selected : [selected];
    // Avoid duplicates
    newFiles.forEach(file => {
      if (!attachments.value.includes(file)) {
        attachments.value.push(file);
      }
    });
  } catch (e) {
    console.error("Failed to select attachments:", e);
  }
}

function removeAttachment(index: number) {
  attachments.value.splice(index, 1);
}

function getFileName(path: string) {
  return path.split(/[/\\]/).pop() || path;
}

const toggleRecipientSelection = (r: Recipient) => {
    const index = selectedRecipients.value.findIndex(item => item.email === r.email);
    if (index === -1) {
      selectedRecipients.value.push({ ...r });
    } else {
      selectedRecipients.value.splice(index, 1);
    }
  };

  const isRecipientSelected = (email: string) => {
    return selectedRecipients.value.some(item => item.email === email);
  };

  const toggleGroupSelection = (group: ContactGroup) => {
    const allSelected = group.recipients.every(r => isRecipientSelected(r.email));
    if (allSelected) {
      // Unselect all in this group
      const groupEmails = group.recipients.map(r => r.email);
      selectedRecipients.value = selectedRecipients.value.filter(r => !groupEmails.includes(r.email));
    } else {
      // Select all in this group (avoid duplicates)
      group.recipients.forEach(r => {
        if (!isRecipientSelected(r.email)) {
          selectedRecipients.value.push({ ...r });
        }
      });
    }
  };

  // Actions
async function saveData() {
  try {
    const data: RecipientData = {
      groups: groupList.value.map(g => ({
        name: g.name,
        recipients: g.recipients.map(r => ({
          email: r.email,
          title: r.title,
          content: r.content || ""
        }))
      }))
    };
    
    await invoke("save_recipients", { data });
    recipientData.value = data;
  } catch (e) {
    console.error("Failed to save data:", e);
  }
}

async function loadData() {
  try {
    accounts.value = await invoke("load_email_accounts");
    const data: RecipientData = await invoke("load_recipients");
    recipientData.value = data;
    
    // Convert to reactive group list
    groupList.value = data.groups.map(g => ({
      name: g.name,
      recipients: g.recipients.map(r => ({
        ...r,
        group_name: g.name,
        name: r.title
      })),
      collapsed: true
    }));
    
    // Set default account: prioritize "hualiang"
    const keys = Object.keys(accounts.value);
    if (keys.length > 0) {
      if (keys.includes("hualiang")) {
        selectedAccountKey.value = "hualiang";
      } else {
        selectedAccountKey.value = keys[0];
      }
      updateConfigFromAccount(selectedAccountKey.value);
    }
  } catch (e) {
    console.error("Failed to load data:", e);
    alert("加载数据失败: " + e);
  }
}

function updateConfigFromAccount(key: string) {
  const acc = accounts.value[key];
  if (acc) {
    config.value = {
      smtp_server: acc.smtp_server,
      smtp_port: acc.smtp_port,
      sender: acc.sender,
      password: acc.password,
      sender_name: acc.sender_name,
    };
  }
}

async function importAccounts() {
  try {
    const result = await invoke("import_email_accounts") as Record<string, EmailAccount>;
    accounts.value = result;
    const keys = Object.keys(result);
    if (keys.length > 0) {
      selectedAccountKey.value = keys[0];
      updateConfigFromAccount(selectedAccountKey.value);
    }
    alert("账号导入成功！");
  } catch (e) {
    if (e !== "取消导入") {
      alert("导入失败: " + e);
    }
  }
}

async function importRecipients() {
  try {
    const result = await invoke("import_recipients") as RecipientData;
    recipientData.value = result;
    // Update groupList
    groupList.value = result.groups.map(g => ({
      name: g.name,
      recipients: g.recipients.map(r => ({
        ...r,
        group_name: g.name,
        name: r.title
      })),
      collapsed: true
    }));
    alert("联系人导入成功！");
  } catch (e) {
    if (e !== "取消导入") {
      alert("导入失败: " + e);
    }
  }
}

async function sendEmail() {
  try {
    if (selectedRecipients.value.length === 0 && !recipient.value.email) {
      alert("请输入收件人");
      return;
    }

    const recipientsToSend = [...selectedRecipients.value];
    if (recipientsToSend.length === 0 && recipient.value.email) {
      recipientsToSend.push({ ...recipient.value, title: recipient.value.email });
    }

    const mailerConfig = {
      ...config.value,
      title: emailSubject.value,
      content: emailContent.value
    };

    for (const r of recipientsToSend) {
      await invoke("send_email", {
        config: mailerConfig,
        recipient: {
          ...r,
          title: emailSubject.value,
          content: emailContent.value,
          group_name: r.group_name || "未分组",
          name: r.name || r.title || r.email
        },
        attachments: attachments.value,
      });
    }

    alert("任务已加入队列！");
    activeTab.value = "tasks";
    updateTasks();
  } catch (e) {
    alert("Error: " + e);
  }
}

// Poll tasks
onMounted(() => {
  loadData();
  setInterval(updateTasks, 2000);
});
</script>

<template>
  <div class="flex h-screen w-full bg-white text-gray-800 font-sans">
    <!-- Sidebar -->
    <div class="w-64 border-r border-gray-200 flex flex-col bg-gray-50">
      <!-- User Account Info -->
      <div class="p-4 border-b border-gray-200">
        <h2 class="text-[10px] font-bold text-gray-400 uppercase tracking-widest mb-4">当前账户</h2>
        
        <div class="flex items-center space-x-3 mb-4">
          <div class="w-10 h-10 shrink-0 rounded-full bg-blue-600 flex items-center justify-center text-white font-bold shadow-sm">
            {{ config.sender_name ? config.sender_name.charAt(0).toUpperCase() : '?' }}
          </div>
          <div class="text-sm overflow-hidden min-w-0">
            <p class="font-bold text-gray-900 truncate">{{ config.sender_name || '未设置名称' }}</p>
            <p class="text-gray-500 text-xs truncate">{{ config.sender || '未设置账号' }}</p>
          </div>
        </div>

        <select 
          v-model="selectedAccountKey" 
          @change="updateConfigFromAccount(selectedAccountKey)"
          class="w-full bg-white border border-gray-200 rounded-md px-2 py-1.5 text-xs outline-none focus:ring-1 focus:ring-blue-500 transition-all hover:border-gray-300"
        >
          <option v-for="key in sortedAccountKeys" :key="key" :value="key">
            {{ key }}
          </option>
        </select>
      </div>
      
      <nav class="flex-1 px-3 space-y-1 mt-6">
        <button
          @click="activeTab = 'compose'"
          :class="['w-full text-left px-4 py-2.5 rounded-lg text-sm font-semibold transition-all flex items-center space-x-3', activeTab === 'compose' ? 'bg-blue-600 text-white shadow-md shadow-blue-100' : 'text-gray-600 hover:bg-white hover:text-blue-600']"
        >
          <span>写邮件</span>
        </button>
        <button
          @click="activeTab = 'tasks'"
          :class="['w-full text-left px-4 py-2.5 rounded-lg text-sm font-semibold transition-all flex items-center space-x-3', activeTab === 'tasks' ? 'bg-blue-600 text-white shadow-md shadow-blue-100' : 'text-gray-600 hover:bg-white hover:text-blue-600']"
        >
          <span>任务队列</span>
        </button>
        <button
          @click="activeTab = 'settings'"
          :class="['w-full text-left px-4 py-2.5 rounded-lg text-sm font-semibold transition-all flex items-center space-x-3', activeTab === 'settings' ? 'bg-blue-600 text-white shadow-md shadow-blue-100' : 'text-gray-600 hover:bg-white hover:text-blue-600']"
        >
          <span>设置</span>
        </button>
      </nav>

      <div class="p-4 border-t border-gray-200">
        <div class="flex items-center justify-between text-[10px] font-bold text-gray-400 uppercase tracking-widest mb-1">
          <span>系统状态</span>
          <span class="w-2 h-2 rounded-full bg-green-500"></span>
        </div>
        <p class="text-[10px] text-gray-400 font-medium">Mail System v2.0</p>
      </div>
    </div>

    <!-- Main Content -->
    <div class="flex-1 flex flex-col overflow-hidden">
      
      <!-- Compose View -->
      <div v-if="activeTab === 'compose'" class="flex-1 flex overflow-hidden">
        <!-- Contacts Column -->
        <div class="w-72 border-r border-gray-100 flex flex-col bg-white">
          <div class="p-4 border-b border-gray-50 bg-gray-50/50">
            <div class="flex items-center justify-between mb-3">
              <h3 class="text-sm font-bold text-gray-900">联系人</h3>
              <div class="flex items-center space-x-1.5">
                <span class="text-[10px] bg-blue-100 text-blue-600 px-2 py-0.5 rounded-full font-bold mr-1">
                  {{ selectedRecipients.length > 0 ? `${selectedRecipients.length} 已选` : `${recipientData.groups.reduce((acc, g) => acc + g.recipients.length, 0)} 总计` }}
                </span>
                <div class="flex items-center border border-gray-200 rounded overflow-hidden">
                  <button 
                    @click="expandAll"
                    class="p-1 hover:bg-gray-100 bg-white transition-colors border-r border-gray-200"
                    title="全部展开"
                  >
                    <span class="text-[10px] block leading-none">展开</span>
                  </button>
                  <button 
                    @click="collapseAll"
                    class="p-1 hover:bg-gray-100 bg-white transition-colors"
                    title="全部收起"
                  >
                    <span class="text-[10px] block leading-none">收起</span>
                  </button>
                </div>
              </div>
            </div>
            <!-- Add Buttons -->
            <div class="flex items-center gap-2">
              <button 
                @click="addGroup"
                class="flex-1 bg-white border border-gray-200 hover:border-blue-500 hover:text-blue-600 text-gray-600 text-[10px] font-bold py-1.5 rounded transition-all flex items-center justify-center gap-1 shadow-sm"
              >
                <span>📁</span>
                <span>添加分组</span>
              </button>
              <button 
                @click="addContact"
                class="flex-1 bg-white border border-gray-200 hover:border-blue-500 hover:text-blue-600 text-gray-600 text-[10px] font-bold py-1.5 rounded transition-all flex items-center justify-center gap-1 shadow-sm"
              >
                <span>👤</span>
                <span>添加联系人</span>
              </button>
            </div>
          </div>
          
          <div class="flex-1 overflow-y-auto custom-scrollbar">
            <draggable 
              v-model="groupList" 
              item-key="name"
              handle=".group-handle"
              ghost-class="opacity-50"
              :animation="200"
              :force-fallback="true"
              @change="saveData"
            >
              <template #item="{ element: group }">
                <div class="mb-2 select-none">
                  <!-- Group Header -->
                  <div class="px-4 py-2 bg-gray-50 text-[11px] font-bold text-gray-500 uppercase tracking-wider sticky top-0 z-10 border-b border-gray-100 flex justify-between items-center hover:bg-gray-100 transition-colors group/header">
                    <div class="flex items-center space-x-2 flex-1 cursor-pointer" @click="group.collapsed = !group.collapsed">
                      <span class="text-[10px] transition-transform duration-200 w-3 inline-block text-center" :class="{ '-rotate-90': group.collapsed }">▼</span>
                      <span>{{ group.name }}</span>
                      <button 
                        @click.stop="openEditGroupModal(group)"
                        class="opacity-0 group-hover/header:opacity-100 hover:text-blue-600 transition-all p-1"
                        title="重命名分组"
                      >
                        <svg xmlns="http://www.w3.org/2000/svg" class="h-3 w-3" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                          <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M15.232 5.232l3.536 3.536m-2.036-5.036a2.5 2.5 0 113.536 3.536L6.5 21.036H3v-3.572L16.732 3.732z" />
                        </svg>
                      </button>
                    </div>
                    <div class="flex items-center space-x-3">
                      <!-- Group Multi-select checkbox -->
                      <div 
                        @click.stop="toggleGroupSelection(group)"
                        class="cursor-pointer w-4 h-4 border rounded flex items-center justify-center transition-colors"
                        :class="group.recipients.every((r: Recipient) => isRecipientSelected(r.email)) && group.recipients.length > 0 ? 'bg-blue-500 border-blue-500' : 'bg-white border-gray-300 hover:border-blue-400'"
                      >
                        <svg v-if="group.recipients.every((r: Recipient) => isRecipientSelected(r.email)) && group.recipients.length > 0" xmlns="http://www.w3.org/2000/svg" class="h-3 w-3 text-white" viewBox="0 0 20 20" fill="currentColor">
                          <path fill-rule="evenodd" d="M16.707 5.293a1 1 0 010 1.414l-8 8a1 1 0 01-1.414 0l-4-4a1 1 0 011.414-1.414L8 12.586l7.293-7.293a1 1 0 011.414 0z" clip-rule="evenodd" />
                        </svg>
                        <div v-else-if="group.recipients.some((r: Recipient) => isRecipientSelected(r.email))" class="w-2 h-0.5 bg-blue-500 rounded-full"></div>
                      </div>
                      <span class="text-[10px] opacity-60">{{ group.recipients.length }}</span>
                      <div class="group-handle cursor-move text-gray-400 hover:text-blue-500 p-1 -mr-1 transition-colors">
                        <svg xmlns="http://www.w3.org/2000/svg" class="h-4 w-4" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                          <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 8h16M4 16h16" />
                        </svg>
                      </div>
                    </div>
                  </div>
                  
                  <!-- Group Members -->
                  <draggable 
                    v-show="!group.collapsed"
                    v-model="group.recipients" 
                    item-key="email"
                    group="people"
                    handle=".contact-handle"
                    ghost-class="bg-blue-100"
                    :animation="200"
                    :force-fallback="true"
                    class="min-h-[10px] py-1"
                    @change="saveData"
                  >
                    <template #item="{ element: r }">
                      <div 
                        @click="toggleRecipientSelection(r)"
                        @contextmenu="handleContextMenu($event, r, group)"
                        class="px-4 py-3 border-b border-gray-50 hover:bg-blue-50 cursor-pointer transition-all group relative flex items-center justify-between select-none"
                        :class="{ 'bg-blue-50/50 border-l-4 border-blue-500 pl-3': isRecipientSelected(r.email) }"
                      >
                        <div class="flex items-center space-x-3 flex-1 min-w-0">
                          <!-- Contact Checkbox -->
                          <div 
                            class="w-4 h-4 border rounded flex items-center justify-center transition-colors shrink-0"
                            :class="isRecipientSelected(r.email) ? 'bg-blue-500 border-blue-500' : 'bg-white border-gray-300 group-hover:border-blue-400'"
                          >
                            <svg v-if="isRecipientSelected(r.email)" xmlns="http://www.w3.org/2000/svg" class="h-3 w-3 text-white" viewBox="0 0 20 20" fill="currentColor">
                              <path fill-rule="evenodd" d="M16.707 5.293a1 1 0 010 1.414l-8 8a1 1 0 01-1.414 0l-4-4a1 1 0 011.414-1.414L8 12.586l7.293-7.293a1 1 0 011.414 0z" clip-rule="evenodd" />
                            </svg>
                          </div>
                          <div class="flex flex-col min-w-0">
                            <span class="text-sm font-semibold text-gray-900 group-hover:text-blue-700 transition-colors truncate">{{ r.title }}</span>
                            <span class="text-[11px] text-gray-500 font-medium truncate mt-0.5">{{ r.email }}</span>
                          </div>
                        </div>
                        <div class="contact-handle cursor-move text-gray-300 hover:text-blue-400 opacity-0 group-hover:opacity-100 transition-all p-1 -mr-1">
                          <svg xmlns="http://www.w3.org/2000/svg" class="h-4 w-4" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                            <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 8h16M4 16h16" />
                          </svg>
                        </div>
                      </div>
                    </template>
                  </draggable>
                </div>
              </template>
            </draggable>
            
            <div v-if="groupList.length === 0" class="p-8 text-center text-gray-400">
              <p class="text-xs">未找到联系人</p>
            </div>
          </div>
        </div>

        <!-- Attachments Column -->
        <div class="w-[400px] border-r border-gray-100 flex flex-col bg-white">
          <div class="p-4 border-b border-gray-50 flex items-center justify-between bg-gray-50/50">
            <h3 class="text-sm font-bold text-gray-900">附件</h3>
            <button 
              @click="addAttachments"
              class="text-[10px] bg-blue-600 hover:bg-blue-700 text-white px-2 py-1 rounded font-bold transition-colors"
            >
              添加 +
            </button>
          </div>
          
          <div class="flex-1 overflow-y-auto custom-scrollbar p-2">
            <div v-if="attachments.length === 0" class="h-full flex flex-col items-center justify-center text-gray-400 p-4 text-center">
              <div class="text-2xl mb-2">📎</div>
              <p class="text-[11px]">未添加附件</p>
              <button @click="addAttachments" class="mt-2 text-blue-500 text-[10px] hover:underline">点击上传</button>
            </div>
            
            <div v-else class="space-y-2">
              <div 
                v-for="(file, index) in attachments" 
                :key="file"
                class="group bg-gray-50 border border-gray-100 rounded p-2 flex items-start justify-between hover:border-blue-200 transition-all"
              >
                <div class="flex items-start space-x-2 overflow-hidden">
                  <span class="text-blue-500 mt-0.5">📄</span>
                  <div class="flex flex-col overflow-hidden">
                    <span class="text-[11px] font-semibold text-gray-800 truncate" :title="file">
                      {{ getFileName(file) }}
                    </span>
                    <span class="text-[9px] text-gray-400 truncate">{{ file }}</span>
                  </div>
                </div>
                <button 
                  @click="removeAttachment(index)"
                  class="text-gray-300 hover:text-red-500 transition-colors p-0.5"
                >
                  ✕
                </button>
              </div>
            </div>
          </div>
          
          <div v-if="attachments.length > 0" class="p-3 border-t border-gray-50 bg-gray-50/30">
            <div class="flex justify-between items-center text-[10px] font-bold text-gray-500 uppercase">
              <span>总文件数</span>
              <span>{{ attachments.length }}</span>
            </div>
          </div>
        </div>

        <!-- Editor Side -->
        <div class="flex-1 overflow-y-auto p-8 max-w-3xl mx-auto w-full">
          <h2 class="text-2xl font-bold mb-8 text-gray-900">新建邮件</h2>
          
          <div class="space-y-6">
            <!-- Recipients List Box -->
            <div class="space-y-2">
              <label class="text-xs font-bold text-gray-400 uppercase tracking-widest">收件人</label>
              <div class="min-h-[100px] max-h-[200px] overflow-y-auto border border-gray-200 rounded-lg p-3 bg-gray-50/50 focus-within:border-blue-500 focus-within:ring-1 focus-within:ring-blue-500 transition-all">
                <div v-if="selectedRecipients.length === 0" class="text-sm text-gray-400 h-full flex items-center justify-center italic">
                  从左侧选择联系人或在下方输入邮箱...
                </div>
                <div class="flex flex-wrap gap-2">
                  <div 
                    v-for="r in selectedRecipients" 
                    :key="r.email"
                    class="flex items-center bg-white border border-gray-200 rounded-md px-2 py-1 shadow-sm group hover:border-blue-300 transition-colors"
                  >
                    <div class="flex flex-col mr-2">
                      <span class="text-xs font-medium text-gray-700">{{ r.title || '无备注' }}</span>
                      <span class="text-[10px] text-gray-400">{{ r.email }}</span>
                    </div>
                    <button 
                      @click="toggleRecipientSelection(r)"
                      class="text-gray-400 hover:text-red-500 transition-colors p-0.5"
                    >
                      <svg xmlns="http://www.w3.org/2000/svg" class="h-3.5 w-3.5" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M6 18L18 6M6 6l12 12" />
                      </svg>
                    </button>
                  </div>
                </div>
              </div>
              <!-- Manual Input -->
              <div class="flex space-x-2">
                <input 
                  type="text" 
                  v-model="recipient.email"
                  placeholder="输入邮箱地址并按回车添加..."
                  @keyup.enter="if(recipient.email) { toggleRecipientSelection({email: recipient.email, title: '', content: ''}); recipient.email = '' }"
                  class="flex-1 bg-transparent border-b border-gray-200 py-2 text-sm outline-none focus:border-blue-500 transition-all"
                />
              </div>
            </div>

            <div class="space-y-2">
              <label class="text-xs font-bold text-gray-400 uppercase tracking-widest">主题</label>
              <input 
                type="text" 
                v-model="emailSubject"
                placeholder="输入邮件主题"
                class="w-full bg-transparent border-b border-gray-200 py-2 text-sm outline-none focus:border-blue-500 transition-all"
              />
            </div>

            <div class="space-y-2">
              <label class="text-xs font-bold text-gray-400 uppercase tracking-widest">内容</label>
              <textarea 
                v-model="emailContent"
                placeholder="在这里输入您的邮件内容..."
                class="w-full h-64 bg-gray-50 border border-gray-200 rounded-lg p-4 text-sm outline-none focus:border-blue-500 transition-all resize-none"
              ></textarea>
            </div>

            <div class="flex justify-end pt-4">
              <button 
                @click="sendEmail"
                class="bg-blue-600 text-white px-8 py-2.5 rounded-lg text-sm font-bold shadow-lg shadow-blue-200 hover:bg-blue-700 active:transform active:scale-95 transition-all"
              >
                发送邮件
              </button>
            </div>
          </div>
        </div>
      </div>

      <!-- Task Queue View -->
      <div v-if="activeTab === 'tasks'" class="flex-1 flex flex-col h-full">
        <div class="border-b border-gray-200 px-8 py-4 bg-white sticky top-0">
          <h2 class="text-xl font-bold">发送队列</h2>
        </div>
        <div class="flex-1 overflow-y-auto p-8">
          <div class="space-y-3">
            <div v-for="task in tasks" :key="task.id" 
              class="flex flex-col p-4 bg-white border border-gray-100 rounded-lg shadow-sm hover:shadow-md transition-shadow cursor-pointer"
              @click="toggleTaskExpansion(task.id)">
              <div class="flex items-center">
                <div class="flex-1">
                  <div class="flex items-center space-x-2">
                    <span class="font-medium text-gray-900">{{ task.recipient.email }}</span>
                    <span 
                      :class="{
                        'bg-yellow-100 text-yellow-800': task.status === 'pending',
                        'bg-blue-100 text-blue-800': task.status === 'sending',
                        'bg-green-100 text-green-800': task.status === 'completed',
                        'bg-red-100 text-red-800': task.status === 'failed'
                      }"
                      class="px-2 py-0.5 rounded-full text-xs font-medium uppercase tracking-wide"
                    >
                      {{ 
                        task.status === 'pending' ? '等待中' :
                        task.status === 'sending' ? '发送中' :
                        task.status === 'completed' ? '已完成' :
                        task.status === 'failed' ? '失败' : task.status
                      }}
                    </span>
                  </div>
                  <!-- Progress Bar -->
                  <div class="mt-3 max-w-md">
                    <div class="flex justify-between items-center mb-1">
                      <div class="flex items-center space-x-2">
                        <span class="text-xs text-gray-500">{{ task.recipient.title }}</span>
                        <span class="text-[10px] text-blue-500 font-mono bg-blue-50 px-1.5 py-0.5 rounded border border-blue-100">
                          {{ task.id.slice(0, 8) }}
                        </span>
                      </div>
                      <span class="text-[10px] font-mono text-gray-400">
                        {{ 
                          task.status === 'completed' ? '100%' : 
                          task.status === 'sending' ? '65%' : 
                          task.status === 'failed' ? '!' : '0%' 
                        }}
                      </span>
                    </div>
                    <div class="w-full bg-gray-100 rounded-full h-1.5 overflow-hidden">
                      <div 
                        :class="{
                          'bg-yellow-400': task.status === 'pending',
                          'bg-blue-500 animate-pulse': task.status === 'sending',
                          'bg-green-500': task.status === 'completed',
                          'bg-red-500': task.status === 'failed'
                        }"
                        class="h-full transition-all duration-500 ease-out"
                        :style="{ 
                          width: task.status === 'completed' ? '100%' : 
                                 task.status === 'sending' ? '65%' : 
                                 task.status === 'failed' ? '100%' : '5%' 
                        }"
                      ></div>
                    </div>
                  </div>
                </div>
                <div v-if="task.status === 'completed' || task.status === 'failed'" class="ml-4 flex items-center">
                  <button 
                    @click.stop="openLogFile(task.start_time)"
                    class="p-2 text-gray-400 hover:text-blue-600 hover:bg-blue-50 rounded-lg transition-all border border-transparent hover:border-blue-100 group/btn"
                    title="打开当天日志文件"
                  >
                    <svg xmlns="http://www.w3.org/2000/svg" class="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                      <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z" />
                    </svg>
                  </button>
                </div>
              </div>

              <div v-if="isTaskExpanded(task.id)" class="mt-4 pt-4 border-t border-gray-50 text-[11px] space-y-3 animate-fade-in" @click.stop>
                <div class="bg-gray-50 p-3 rounded">
                  <div class="text-gray-400 mb-2 font-bold uppercase text-[10px] tracking-wider">附件列表预览</div>
                  <div v-if="task.attachments.length > 0" class="space-y-1 max-h-40 overflow-y-auto">
                    <div v-for="file in task.attachments" :key="file" class="flex items-center text-gray-600">
                      <span class="mr-2">📄</span>
                      <span class="truncate">{{ getFileName(file) }}</span>
                    </div>
                  </div>
                  <div v-else class="text-gray-400 italic">无附件</div>
                </div>
                <div v-if="task.error" class="text-red-600 bg-red-50 p-2 rounded border border-red-100">
                  <div class="font-bold text-[10px] uppercase mb-1">错误详情</div>
                  {{ task.error }}
                </div>
              </div>
            </div>
            
            <div v-if="tasks.length === 0" class="text-center py-12 text-gray-400">
              队列中没有任务
            </div>
          </div>
        </div>
      </div>

      <!-- Settings View -->
      <div v-if="activeTab === 'settings'" class="flex-1 overflow-y-auto p-8 w-full">
        <h2 class="text-2xl font-bold mb-8">账户设置</h2>
        
        <div class="space-y-6 max-w-2xl ml-4">
          <div class="grid grid-cols-2 gap-6">
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-1">发件人名称</label>
              <input v-model="config.sender_name" type="text" class="w-full border border-gray-300 rounded-md px-3 py-2 outline-none focus:ring-1 focus:ring-blue-500" />
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-1">发件人邮箱</label>
              <input v-model="config.sender" type="email" class="w-full border border-gray-300 rounded-md px-3 py-2 outline-none focus:ring-1 focus:ring-blue-500" />
            </div>
          </div>
          
          <div class="grid grid-cols-3 gap-6">
            <div class="col-span-2">
              <label class="block text-sm font-medium text-gray-700 mb-1">SMTP 服务器</label>
              <input v-model="config.smtp_server" type="text" class="w-full border border-gray-300 rounded-md px-3 py-2 outline-none focus:ring-1 focus:ring-blue-500" />
            </div>
            <div>
              <label class="block text-sm font-medium text-gray-700 mb-1">端口</label>
              <input v-model.number="config.smtp_port" type="number" class="w-full border border-gray-300 rounded-md px-3 py-2 outline-none focus:ring-1 focus:ring-blue-500" />
            </div>
          </div>
          
          <div>
            <label class="block text-sm font-medium text-gray-700 mb-1">密码 / 授权码</label>
            <input v-model="config.password" type="password" class="w-full border border-gray-300 rounded-md px-3 py-2 outline-none focus:ring-1 focus:ring-blue-500" placeholder="••••••••" />
          </div>
          
          <div class="bg-blue-50 p-4 rounded-md text-sm text-blue-800">
            注：这些设置当前仅在本次会话的内存中存储。在完整实现中，它们将被保存到磁盘。
          </div>

          <div class="pt-6 border-t border-gray-200">
            <h3 class="text-sm font-bold text-gray-900 mb-4">数据导入</h3>
            <div class="flex flex-wrap gap-4">
              <button 
                @click="importAccounts"
                class="bg-white border border-gray-300 hover:border-blue-500 hover:text-blue-600 text-gray-700 px-4 py-2 rounded-md text-sm transition-all flex items-center space-x-2 shadow-sm"
              >
                <span>📥</span>
                <span>导入账号信息</span>
              </button>
              <button 
                @click="importRecipients"
                class="bg-white border border-gray-300 hover:border-blue-500 hover:text-blue-600 text-gray-700 px-4 py-2 rounded-md text-sm transition-all flex items-center space-x-2 shadow-sm"
              >
                <span>📥</span>
                <span>导入联系人信息</span>
              </button>
            </div>
            <p class="mt-2 text-xs text-gray-400">支持从外部 .json 文件导入配置，导入后将覆盖当前应用内的数据并自动保存。</p>
          </div>
        </div>
      </div>
      
    </div>

    <!-- Context Menu -->
    <div 
      v-if="contextMenu.show" 
      class="fixed z-50 bg-white border border-gray-200 rounded-lg shadow-xl py-1 w-48 text-sm text-gray-700 overflow-visible"
      :style="{ top: contextMenu.y + 'px', left: contextMenu.x + 'px' }"
      @click.stop
    >
      <!-- Move To -->
      <div 
        class="relative group/submenu"
        @mouseenter="contextMenu.showSubMenu = 'move'"
        @mouseleave="contextMenu.showSubMenu = ''"
      >
        <div class="px-4 py-2 hover:bg-blue-50 hover:text-blue-600 cursor-pointer flex items-center justify-between">
          <span class="flex items-center gap-2"><span>📦</span> 移动到</span>
          <span>›</span>
        </div>
        <!-- Submenu -->
        <div 
          v-if="contextMenu.showSubMenu === 'move'"
          class="absolute left-full top-0 ml-px bg-white border border-gray-200 rounded-lg shadow-xl py-1 w-48 max-h-64 overflow-y-auto"
        >
          <div 
            v-for="g in groupList" 
            :key="g.name"
            @click="moveContact(g)"
            class="px-4 py-2 hover:bg-blue-50 hover:text-blue-600 cursor-pointer truncate"
            :class="{ 'text-blue-600 font-bold bg-blue-50': g.name === contextMenu.targetGroup?.name }"
          >
            {{ g.name }}
          </div>
        </div>
      </div>

      <!-- Copy To -->
      <div 
        class="relative group/submenu"
        @mouseenter="contextMenu.showSubMenu = 'copy'"
        @mouseleave="contextMenu.showSubMenu = ''"
      >
        <div class="px-4 py-2 hover:bg-blue-50 hover:text-blue-600 cursor-pointer flex items-center justify-between">
          <span class="flex items-center gap-2"><span>📋</span> 复制到</span>
          <span>›</span>
        </div>
        <!-- Submenu -->
        <div 
          v-if="contextMenu.showSubMenu === 'copy'"
          class="absolute left-full top-0 ml-px bg-white border border-gray-200 rounded-lg shadow-xl py-1 w-48 max-h-64 overflow-y-auto"
        >
          <div 
            v-for="g in groupList" 
            :key="g.name"
            @click="copyContact(g)"
            class="px-4 py-2 hover:bg-blue-50 hover:text-blue-600 cursor-pointer truncate"
          >
            {{ g.name }}
          </div>
        </div>
      </div>

      <div class="h-px bg-gray-100 my-1"></div>

      <!-- Edit Contact -->
      <div 
        @click="openEditContactModal(contextMenu.targetContact, contextMenu.targetGroup)"
        class="px-4 py-2 hover:bg-blue-50 hover:text-blue-600 cursor-pointer flex items-center gap-2"
      >
        <span>✏️</span> 编辑联系人
      </div>

      <div class="h-px bg-gray-100 my-1"></div>

      <!-- Delete -->
      <div 
        @click="deleteContact"
        class="px-4 py-2 hover:bg-red-50 text-red-600 cursor-pointer flex items-center gap-2"
      >
        <span>🗑️</span> 删除
      </div>
    </div>

    <!-- Edit Group Modal -->
    <div v-if="editGroupModal.show" class="fixed inset-0 z-[60] flex items-center justify-center bg-black/40 backdrop-blur-sm">
      <div class="bg-white rounded-xl shadow-2xl w-96 overflow-hidden animate-in fade-in zoom-in duration-200">
        <div class="px-6 py-4 border-b border-gray-100 flex items-center justify-between bg-gray-50/50">
          <h3 class="font-bold text-gray-900">重命名分组</h3>
          <button @click="editGroupModal.show = false" class="text-gray-400 hover:text-gray-600 transition-colors">✕</button>
        </div>
        <div class="p-6">
          <label class="block text-xs font-bold text-gray-400 uppercase tracking-widest mb-2">分组名称</label>
          <input 
            v-model="editGroupModal.newName" 
            type="text" 
            class="w-full border border-gray-200 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all"
            placeholder="输入新的分组名称"
            @keyup.enter="updateGroupName"
          />
        </div>
        <div class="px-6 py-4 bg-gray-50 flex justify-end gap-3">
          <button @click="editGroupModal.show = false" class="px-4 py-2 text-sm font-medium text-gray-600 hover:bg-gray-200 rounded-lg transition-colors">取消</button>
          <button @click="updateGroupName" class="px-4 py-2 text-sm font-bold text-white bg-blue-600 hover:bg-blue-700 rounded-lg shadow-md shadow-blue-200 transition-all">保存修改</button>
        </div>
      </div>
    </div>

    <!-- Edit Contact Modal -->
    <div v-if="editContactModal.show" class="fixed inset-0 z-[60] flex items-center justify-center bg-black/40 backdrop-blur-sm">
      <div class="bg-white rounded-xl shadow-2xl w-[450px] overflow-hidden animate-in fade-in zoom-in duration-200">
        <div class="px-6 py-4 border-b border-gray-100 flex items-center justify-between bg-gray-50/50">
          <h3 class="font-bold text-gray-900">编辑联系人</h3>
          <button @click="editContactModal.show = false" class="text-gray-400 hover:text-gray-600 transition-colors">✕</button>
        </div>
        <div class="p-6 space-y-4">
          <div>
            <label class="block text-xs font-bold text-gray-400 uppercase tracking-widest mb-2">姓名 / 标题</label>
            <input 
              v-model="editContactModal.contact.title" 
              type="text" 
              class="w-full border border-gray-200 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all"
              placeholder="联系人姓名"
            />
          </div>
          <div>
            <label class="block text-xs font-bold text-gray-400 uppercase tracking-widest mb-2">邮箱地址</label>
            <input 
              v-model="editContactModal.contact.email" 
              type="email" 
              class="w-full border border-gray-200 rounded-lg px-3 py-2 text-sm outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-500 transition-all"
              placeholder="email@example.com"
              @keyup.enter="updateContact"
            />
          </div>
        </div>
        <div class="px-6 py-4 bg-gray-50 flex justify-end gap-3">
          <button @click="editContactModal.show = false" class="px-4 py-2 text-sm font-medium text-gray-600 hover:bg-gray-200 rounded-lg transition-colors">取消</button>
          <button @click="updateContact" class="px-4 py-2 text-sm font-bold text-white bg-blue-600 hover:bg-blue-700 rounded-lg shadow-md shadow-blue-200 transition-all">保存修改</button>
        </div>
      </div>
    </div>
  </div>
</template>

<style>
/* Custom Scrollbar */
::-webkit-scrollbar {
  width: 8px;
}
::-webkit-scrollbar-track {
  background: transparent;
}
::-webkit-scrollbar-thumb {
  background-color: #e5e7eb;
  border-radius: 4px;
}
::-webkit-scrollbar-thumb:hover {
  background-color: #d1d5db;
}
</style>
