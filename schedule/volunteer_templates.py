# volunteer_templates.py

VOLUNTEER_SIGNUP_HTML = """
<!doctype html>
<html lang="{{ 'zh' if zh else 'en' }}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<link rel="stylesheet" href="/static/css/volunteer-actions.css">
<script defer src="/static/js/volunteer-actions.js"></script>
<link rel="manifest"
      href="/volunteer-manifest.json?v=5">

<link rel="icon"
      type="image/png"
      sizes="192x192"
      href="/static/volunteer_icon_192.png?v=5">

<link rel="apple-touch-icon"
      href="/static/volunteer_icon_512.png?v=5">

<meta name="theme-color"
      content="#00a86b">

<title>蕉赖共修会义工报名</title>

<link rel="stylesheet"
      href="{{ url_for('static', filename='css/toolbox.css') }}">

<style>
/* 报名页：淡竹叶绿背景，保留原有卡片与按钮 */
body { background-color: #F0F8F1 !important; }

/* =========================
   Volunteer Signup V4
   只保留本页专用样式，其余交给 toolbox.css
========================= */

.volunteer-wrap{
    max-width:980px;
    margin:auto;
    padding:20px;
}

.volunteer-hero{
    text-align:center;
    padding:24px 18px 12px;
}

.volunteer-lotus{
    font-size:58px;
    line-height:1;
    margin-bottom:10px;
}

.volunteer-title{
    font-size:46px;
    font-weight:800;
    margin:8px 0;
    color:#8b5a2b;
}

.volunteer-subtitle{
    font-size:26px;
    color:#6b7280;
    line-height:1.7;
    margin:10px 0 0;
}

.volunteer-actions{
    display:grid;
    grid-template-columns:1fr 1fr;
    gap:18px;
    margin:24px 0;
}

.volunteer-actions .btn-tool{
    min-height:92px;
    flex-direction:column;
    line-height:1.35;
    text-align:center;
}

.action-main-text{
    font-size:30px;
    font-weight:bold;
}

.action-sub-text{
    font-size:21px;
    font-weight:bold;
    opacity:.95;
    margin-top:6px;
}

.signup-section{
    display:none;
    margin-top:24px;
}

.branch-search-row{
    display:grid;
    grid-template-columns:120px 1fr;
    gap:14px;
    align-items:center;
}

.branch-toggle-btn{
    height:72px;
    font-size:28px;
    font-weight:bold;
    background:#28a745;
    color:white;
    border:none;
    border-radius:16px;
    cursor:pointer;
}

.signup-form-grid{
    display:flex;
    flex-direction:column;
    gap:22px;
}

.time-grid{
    display:grid;
    grid-template-columns:1fr 1fr;
    gap:20px;
}

.lookup-result{
    font-size:24px;
    margin-top:10px;
    min-height:32px;
}

.form-card-title{
    font-size:36px;
    font-weight:bold;
    text-align:center;
    margin:0 0 18px;
}

.form-card-desc{
    font-size:24px;
    text-align:center;
    color:#6b7280;
    line-height:1.6;
    margin-bottom:26px;
}

.admin-link{
    text-align:right;
    font-size:22px;
    margin:16px 0 0;
}

.confirm-overlay{
    position:fixed;
    inset:0;
    background:rgba(0,0,0,.45);
    display:flex;
    justify-content:center;
    align-items:center;
    z-index:9999;
    padding:18px;
}

.confirm-box{
    background:white;
    width:100%;
    max-width:560px;
    border-radius:22px;
    padding:26px;
    box-shadow:0 8px 25px rgba(0,0,0,.25);
}

.confirm-box h2{
    margin-top:0;
    color:#8b5a2b;
    text-align:center;
    font-size:34px;
}

.confirm-content{
    font-size:26px;
    line-height:1.7;
    color:#333;
}

.confirm-actions{
    display:grid;
    grid-template-columns:1fr 1fr;
    gap:14px;
    margin-top:24px;
}

#keyword::placeholder{
    color:#b79b6b;
}

#keyword:focus{
    background:#fff6d8;
    border-color:#d6a100;
    outline:none;
    box-shadow:0 0 0 4px rgba(214,161,0,.18);
}

@media (max-width:700px){
    .volunteer-wrap{
        padding:12px;
    }

    .volunteer-title{
        font-size:36px;
    }

    .volunteer-subtitle{
        font-size:22px;
    }

    .volunteer-actions,
    .signup-form-grid,
    .time-grid,
    .branch-search-row,
    .confirm-actions{
        grid-template-columns:1fr;
    }

    .volunteer-actions .btn-tool{
        min-height:82px;
    }

    .action-main-text{
        font-size:26px;
    }

    .action-sub-text{
        font-size:19px;
    }

    .confirm-content{
        font-size:20px;
        line-height:1.5;
    }

    .confirm-content p{
        margin:0 0 12px;
    }
}
</style>
</head>

<body>
<div class="volunteer-wrap">

    <div class="card">

        <form method="post" action="/volunteer/logout" style="text-align:right"><button type="submit" style="font-size:16px;padding:8px 14px">退出义工登录</button></form>
        <div class="admin-link">
            <a href="/schedule/admin">🔐 管理员入口</a>
        </div>

        <div class="volunteer-hero">
            <div class="volunteer-lotus">🪷</div>
            <div class="volunteer-title">蕉赖共修会义工报名</div>
            <p class="volunteer-subtitle">
                感恩师兄们发心护持观音堂 🙏<br>
                随缘报名，共同护持道场
            </p>
        </div>

        <p>{{ '身份已验证，请选择报名方式并提交。' if zh else 'Identity verified. Choose a signup option, then submit.' }}</p>
        <div class="volunteer-actions">

            <button
                type="button"
                class="btn-tool btn-green"
                onclick="showDailySignup()">
                <span class="action-main-text">📝 每日报名</span>
                <span class="action-sub-text">今天 / 明天值班报名</span>
            </button>

            <a
                class="btn-tool btn-purple"
                href="/volunteer/my_schedule_search">
                <span class="action-main-text">📋 我的报名</span>
                <span class="action-sub-text">查看 / 修改 / 取消</span>
            </a>

            {% if multi_day_signup_open %}
            <a
                class="btn-tool btn-blue"
                style="background:#ea580c !important;color:#fff;{% if not meal_signup_open %}grid-column:1 / -1;{% endif %}"
                href="/volunteer/prebook">
                <span class="action-main-text">📅 下个月多日报名</span>
                <span class="action-sub-text">一次报名多个日期</span>
            </a>
            {% endif %}

            {% if meal_signup_open %}
            <a
                class="btn-tool btn-red"
                href="/volunteer/meal_status?date={{ meal_date }}">
                <span class="action-main-text">🍱 派餐义工名单</span>
                <span class="action-sub-text">{{ meal_button_date }}　👥 {{ meal_count }}/9</span>
            </a>
            {% endif %}

            {% if food_offering_open %}

            <a
                class="btn-tool btn-teal"
                href="/volunteer/food-offering">

                <span class="action-main-text">
                    🥗 素食结缘报名
                </span>

                <span class="action-sub-text">
                    填写食物名称及份量
                </span>

            </a>

            {% endif %}

        </div>

        <a href="/volunteer/day_schedule"
           class="btn-tool btn-blue btn-full"
           style="display:flex;justify-content:center;text-align:center;margin:0 0 20px;font-size:25px;">
            📋 查看完整值班表
        </a>

        <div class="alert alert-warning">
            🌸 报名后将由系统安排岗位，必要时负责人会调整。<br>
            📢 10:00pm 正式发布前，可自行修改或取消。<br>
            🚫 值班当天如需更改或取消，请必须通知负责人。<br>
            🙏 请以最新正式值班表为准，感恩护持。
        </div>

        {% if scripture_limits %}
    <section id="todayScriptureNotice" style="background:#fff8df;border:1px solid #d9b85a;border-radius:12px;padding:14px;margin:18px 0 0;text-align:left;color:#342b17;font-size:18px;line-height:1.65;overflow-wrap:anywhere;">
      <h3 style="margin:0 0 10px;font-size:21px;color:#805600;">🙏 今日念经须知</h3>
      {% for notice in scripture_limits %}
      <div style="margin:10px 0;">
        <strong style="font-size:18px;">{{ notice.name }}</strong>
        <div><strong>礼佛大忏悔文：</strong><strong style="color:#a71919;">{{ notice.lifo }}</strong></div>
        {% if notice.xfz %}<div><strong>小房子：</strong>{{ notice.xfz }}</div>{% endif %}
        <small style="color:#675b42;">资料：{{ notice.source }}</small>
      </div>
      {% endfor %}
      {% if scripture_limits|length > 1 %}<div style="font-weight:bold;">今日有多个特殊日子，数量不可自行叠加，请向负责人核实。</div>{% endif %}
    </section>
    {% endif %}

        <div class="btn-row" style="margin-top:18px;">
            <a class="btn-tool btn-blue" href="/volunteer/guide">
                📖 义工须知
            </a>
        </div>

    </div>

    <div
        id="daily_signup_box"
        class="card signup-section">

        <h2 class="form-card-title">📝 每日报名</h2>
        <div class="form-card-desc">
            请填写义工资料、日期、岗位和时间。提交前系统会让您再次确认。
        </div>

        <form
            id="daily_signup_form"
            method="post"
            action="/volunteer/signup" data-vol-submit
            data-vol-status="#signupSubmitStatus" data-vol-records="/volunteer/my_schedule"
            onsubmit="return this.dataset.volConfirmed === 'true'">

            <div class="form-group"><label class="form-label">当前报名义工</label>
                <div class="lookup-result" style="color:#176b39;font-weight:bold">{{ login_id }}　{{ login_name }}</div>
                <input type="hidden" name="keyword" id="keyword" value="{{ login_id }}">
                <input type="hidden" name="branch" id="branch" value="CHE">
            </div>

            <div class="signup-form-grid">

                <!-- 日期 -->

                <div class="form-group">

                    <label class="form-label">
                        日期
                        <span class="form-help">Date</span>
                    </label>

                    <input
                        class="form-input"
                        type="date"
                        name="signup_date"
                        value="{{ default_date }}"
                        required>

                </div>


                <!-- 报名项目 -->

                <div class="form-group">

                    <label class="form-label">
                        报名项目
                        <span class="form-help">Signup Type</span>
                    </label>

                    <input
                        type="hidden"
                        name="role"
                        id="role_select"
                        value="值班">

                    <div class="choice-grid">

                        <button
                            type="button"
                            class="choice-btn active"
                            data-role="值班"
                            onclick="selectRole(this)">

                            <span class="choice-icon">🤝</span>
                            <span class="choice-label">值班</span>
                            <span class="choice-help">Duty</span>

                        </button>

                        <button
                            type="button"
                            class="choice-btn"
                            data-role="卫生"
                            id="cleaning_role_button"
                            onclick="selectRole(this)">

                            <span class="choice-icon">🧹</span>
                            <span class="choice-label">卫生</span>
                            <span class="choice-help">Cleaning</span>

                        </button>

                        {% if meal_signup_open %}

                        <button
                            type="button"
                            class="choice-btn"
                            data-role="膳食"
                            onclick="selectRole(this)">

                            <span class="choice-icon">🍱</span>
                            <span class="choice-label">膳食组</span>
                            <span class="choice-help">Meal Team</span>

                        </button>

                        {% endif %}

                        {# 以后开启即可 #}

                        
                    </div>

                </div>


                <!-- 动态展开区域 -->

                <div
                    id="role-detail-area">

                    <!--
                    以后这里自动展开：

                    🛕 供台
                        ○ 设供台
                        ○ 收供台

                    🍱 膳食组
                        ○ 派餐义工
                        ○ 组长

                    🥗 素食结缘
                        分类报名
                    -->

                </div>

                <div
                    id="supply_task_section"
                    class="form-group"
                    style="display:none;">

                    <label class="form-label">
                        供台工作
                        <span class="form-help">Offering Task</span>
                    </label>

                    <input
                        type="hidden"
                        name="supply_task"
                        id="supply_task"
                        value="">

                    <div class="choice-grid">

                        {% if supply_setup_open %}

                        <button
                            type="button"
                            class="choice-btn supply-task-btn"
                            data-supply-task="setup"
                            onclick="selectSupplyTask(this)">

                            <span class="choice-icon">🛕</span>
                            <span class="choice-label">设供台</span>

                            <span class="choice-help">
                                {{ supply_summary.setup.count }}
                                /
                                {{ supply_summary.setup.limit }}
                            </span>

                        </button>

                        {% endif %}


                        {% if supply_remove_open %}

                        <button
                            type="button"
                            class="choice-btn supply-task-btn"
                            data-supply-task="remove"
                            onclick="selectSupplyTask(this)">

                            <span class="choice-icon">📦</span>
                            <span class="choice-label">收供台</span>

                            <span class="choice-help">
                                {{ supply_summary.remove.count }}
                                /
                                {{ supply_summary.remove.limit }}
                            </span>

                        </button>

                        {% endif %}

                    </div>

                    <div class="form-help" style="margin-top:12px;">
                        设供台：大日子早上布置供台<br>
                        收供台：供奉结束后收供品及整理供台
                    </div>

                </div>

                <div id="food_offering_task_section" class="form-group" style="display:none;">

                    <div class="section-title">
                        请选择结缘项目
                    </div>

                    <input
                        type="hidden"
                        name="food_offering_task"
                        id="food_offering_task_input">

                    <div class="choice-grid">

                        <button
                            type="button"
                            class="choice-btn food-offering-task-btn"
                            data-food-offering-task="main_food"
                            onclick="selectFoodOfferingTask(this)">

                            <span class="choice-icon">🍚</span>
                            <span class="choice-label">主食</span>
                            <span class="choice-help">Main Food</span>
                        </button>

                        <button
                            type="button"
                            class="choice-btn food-offering-task-btn"
                            data-food-offering-task="vegetable"
                            onclick="selectFoodOfferingTask(this)">

                            <span class="choice-icon">🥬</span>
                            <span class="choice-label">菜肴</span>
                            <span class="choice-help">Dishes</span>
                        </button>

                        <button
                            type="button"
                            class="choice-btn food-offering-task-btn"
                            data-food-offering-task="dessert"
                            onclick="selectFoodOfferingTask(this)">

                            <span class="choice-icon">🍰</span>
                            <span class="choice-label">甜品</span>
                            <span class="choice-help">Dessert</span>
                        </button>

                        <button
                            type="button"
                            class="choice-btn food-offering-task-btn"
                            data-food-offering-task="fruit"
                            onclick="selectFoodOfferingTask(this)">

                            <span class="choice-icon">🍉</span>
                            <span class="choice-label">水果</span>
                            <span class="choice-help">Fruit</span>
                        </button>

                        <button
                            type="button"
                            class="choice-btn food-offering-task-btn"
                            data-food-offering-task="drink"
                            onclick="selectFoodOfferingTask(this)">

                            <span class="choice-icon">🥤</span>
                            <span class="choice-label">饮料</span>
                            <span class="choice-help">Drinks</span>
                        </button>

                    </div>

                    <div
                        id="food_offering_item_section"
                        class="form-group"
                        style="display:none; margin-top:18px;">

                        <label class="form-label">
                            结缘食物名称
                            <span class="form-help">Food Name</span>
                        </label>

                        <input
                            type="text"
                            class="form-input"
                            name="food_offering_item"
                            id="food_offering_item"
                            maxlength="100"
                            placeholder="例如：炒饭、西瓜、豆浆、红豆汤">

                        <div class="form-help">
                            请写明准备结缘的食物或饮料。
                        </div>

                    </div>

                </div>


                <!-- 时间 -->

                <!-- 只有值班才显示的时间区域 -->
                <div id="duty_section" class="time-grid">

                    <div class="form-group">
                        <label class="form-label">
                            开始时间
                            <span class="form-help">Start Time</span>
                        </label>

                        <select
                            class="form-select"
                            name="start_time"
                            id="start_time"
                            onchange="updateTimeOptions()">

                            {% for t in times %}
                            <option value="{{ t }}">{{ t }}</option>
                            {% endfor %}

                        </select>
                    </div>

                    <div class="form-group">
                        <label class="form-label">
                            结束时间
                            <span class="form-help">End Time</span>
                        </label>

                        <select
                            class="form-select"
                            name="end_time"
                            id="end_time"
                            onchange="updateTimeOptions()">

                            {% for t in times %}
                            <option value="{{ t }}">{{ t }}</option>
                            {% endfor %}

                        </select>
                    </div>

                </div>

                <!-- 所有报名项目都需要这个按钮，所以放在 duty_section 外面 -->
                <div class="vol-action-space"></div>
                <div class="vol-action-dock">
                    <p id="signupDraftStatus" class="vol-action-status" role="status">{{ '尚未提交' if zh else 'Not submitted yet' }}</p>
                    <button
                        type="button"
                        class="btn-tool btn-green btn-full"
                        onclick="openSignupConfirm(event)">
                        {{ '🙏 提交报名' if zh else 'Continue to confirmation' }}
                    </button>
                    <button type="submit" id="dailySignupSubmit" hidden></button>
                </div>

            </div>

        </form>

        <div id="confirm_modal" class="confirm-overlay vol-dialog-overlay" role="dialog" aria-modal="true" aria-labelledby="signupConfirmTitle" style="display:none;">
            <div class="confirm-box vol-dialog-card">
                <h2 id="signupConfirmTitle">{{ '📋 确认报名资料' if zh else 'Review your signup' }}</h2>

                <div id="confirm_content" class="confirm-content vol-dialog-content"></div>

                <div class="confirm-actions vol-dialog-actions">
                    <p id="signupSubmitStatus" class="vol-action-status" role="status"></p>
                    <button
                        type="button"
                        class="btn-tool btn-gray"
                        data-vol-lock="daily_signup_form"
                        onclick="closeSignupConfirm()">
                        {{ '取消' if zh else 'Cancel' }}
                    </button>

                    <button
                        type="button"
                        class="btn-tool btn-green"
                        data-vol-lock="daily_signup_form"
                        onclick="submitSignupForm()">
                        {{ '确认报名' if zh else 'Confirm signup' }}
                    </button>
                </div>
            </div>
        </div>

    </div>

</div>

<script>
const ALL_TIMES = {{ times | tojson }};
const SIGNUP_ZH = {{ zh | tojson }};

let currentVolunteerText = "";
let lookupTimer = null;


/* =========================================================
   时间工具
   ========================================================= */

function parseTimeToMinutes(value) {
    const text = String(value || "")
        .trim()
        .toLowerCase()
        .replace(/\s+/g, "");

    const match = text.match(/^(\d{1,2}):(\d{2})(am|pm)$/);

    if (!match) {
        return null;
    }

    let hour = parseInt(match[1], 10);
    const minute = parseInt(match[2], 10);
    const period = match[3];

    if (period === "pm" && hour !== 12) {
        hour += 12;
    }

    if (period === "am" && hour === 12) {
        hour = 0;
    }

    return hour * 60 + minute;
}


function getCurrentRoundedTimeMinutes() {
    const now = new Date();
    const minutes = now.getHours() * 60 + now.getMinutes();

    // 向下取最近半小时
    return Math.floor(minutes / 30) * 30;
}


function getMalaysiaTodayString() {
    const formatter = new Intl.DateTimeFormat("en-CA", {
        timeZone: "Asia/Kuala_Lumpur",
        year: "numeric",
        month: "2-digit",
        day: "2-digit"
    });

    return formatter.format(new Date());
}


function isSignupDateToday() {
    const dateInput =
        document.querySelector("input[name='signup_date']");

    if (!dateInput) {
        return false;
    }

    return dateInput.value === getMalaysiaTodayString();
}


/* =========================================================
   岗位选择
   ========================================================= */

function selectRole(button) {

    if (button.disabled) return;
    const role = button.dataset.role;

    // 保存岗位到隐藏字段
    const roleInput = document.getElementById("role_select");

    if (roleInput) {
        roleInput.value = role;
    }

    // 只处理最上层的报名项目按钮
    document
        .querySelectorAll('.choice-btn[data-role]')
        .forEach(function (btn) {
            btn.classList.remove("active");
            btn.classList.remove("selected");
        });

    button.classList.add("active");

    const dutySection =
        document.getElementById("duty_section");

    const supplySection =
        document.getElementById("supply_task_section");

    const foodOfferingSection =
    document.getElementById("food_offering_task_section");

    // 先全部隐藏
    if (dutySection) {
        dutySection.style.display = "none";
    }

    if (supplySection) {
        supplySection.style.display = "none";
    }

    if (foodOfferingSection) {
        foodOfferingSection.style.display = "none";
    }

    // 再根据岗位显示对应区域
    if (role === "值班") {

        if (dutySection) {
            dutySection.style.display = "grid";
        }

    } else if (role === "供台") {

        if (supplySection) {
            supplySection.style.display = "block";
        }

    } else if (role === "素食结缘") {

        if (foodOfferingSection) {
            foodOfferingSection.style.display = "block";
        }
    }

    // 离开供台时，清除供台细项
    if (role !== "供台") {

        const supplyInput =
            document.getElementById("supply_task");

        if (supplyInput) {
            supplyInput.value = "";
        }

        document
            .querySelectorAll(".supply-task-btn")
            .forEach(function (btn) {
                btn.classList.remove("active");
                btn.classList.remove("selected");
            });
    }

    // 离开素食结缘时，清除素食细项
    if (role !== "素食结缘") {

        const foodInput =
            document.getElementById(
                "food_offering_task_input"
            );

        if (foodInput) {
            foodInput.value = "";
        }

        const foodItemInput =
            document.getElementById(
                "food_offering_item"
            );

        if (foodItemInput) {
            foodItemInput.value = "";
        }

        const foodItemSection =
            document.getElementById(
                "food_offering_item_section"
            );

        if (foodItemSection) {
            foodItemSection.style.display = "none";
        }

        document
            .querySelectorAll(".food-offering-task-btn")
            .forEach(function (btn) {
                btn.classList.remove("active");
                btn.classList.remove("selected");
            });
    }
}

function selectFoodOfferingTask(button) {

    document
        .querySelectorAll(".food-offering-task-btn")
        .forEach(function (btn) {
            btn.classList.remove("active");
            btn.classList.remove("selected");
        });

    button.classList.add("active");
    button.classList.add("selected");

    const input =
        document.getElementById(
            "food_offering_task_input"
        );

    if (input) {
        input.value =
            button.dataset.foodOfferingTask;
    }

    const itemSection =
        document.getElementById(
            "food_offering_item_section"
        );

    if (itemSection) {
        itemSection.style.display = "block";
    }

    const itemInput =
        document.getElementById(
            "food_offering_item"
        );

    if (itemInput) {
        itemInput.focus();
    }
}


function updateRoleUI(selectedRole) {
    const dutySection =
        document.getElementById("duty_section");

    const supplyTaskSection =
        document.getElementById("supply_task_section");

    const supplyTaskInput =
        document.getElementById("supply_task");

    // 只有值班显示时间
    if (dutySection) {
        dutySection.style.display =
            selectedRole === "值班"
                ? "grid"
                : "none";
    }

    // 只有供台显示设供台 / 收供台
    if (supplyTaskSection) {
        supplyTaskSection.style.display =
            selectedRole === "供台"
                ? "block"
                : "none";
    }

    // 离开供台时清除旧选择
    if (selectedRole !== "供台") {
        if (supplyTaskInput) {
            supplyTaskInput.value = "";
        }

        document
            .querySelectorAll(".supply-task-btn")
            .forEach(function (button) {
                button.classList.remove("active");
            });
    }

    if (selectedRole === "值班") {
        updateTimeOptions();
    }
}

function selectSupplyTask(buttonElement) {
    document
        .querySelectorAll(".supply-task-btn")
        .forEach(function (button) {
            button.classList.remove("active");
        });

    buttonElement.classList.add("active");

    const task =
        buttonElement.dataset.supplyTask || "";

    const supplyTaskInput =
        document.getElementById("supply_task");

    if (supplyTaskInput) {
        supplyTaskInput.value = task;
    }
}

function openFoodOfferingSignup(event) {

    if (event) {
        event.preventDefault();
    }

    // 如果报名表目前是隐藏状态，先打开
    if (typeof showDailySignup === "function") {
        showDailySignup();
    }

    const foodButton = document.querySelector(
        '.choice-btn[data-role="素食结缘"]'
    );

    if (foodButton) {
        selectRole(foodButton);
    }

    const signupBox = document.getElementById(
        "daily_signup_box"
    );

    if (signupBox) {
        signupBox.scrollIntoView({
            behavior: "smooth",
            block: "start"
        });
    }
}


/* =========================================================
   值班时间
   ========================================================= */

function setDefaultDutyTimes() {
    const startSelect = document.getElementById("start_time");
    const endSelect = document.getElementById("end_time");

    if (startSelect) {
        startSelect.value = "10:00am";
    }

    if (endSelect) {
        endSelect.value = "6:00pm";
    }
}


function resetAllTimeOptions() {
    const startSelect = document.getElementById("start_time");
    const endSelect = document.getElementById("end_time");

    if (startSelect) {
        Array.from(startSelect.options).forEach(function (option) {
            option.hidden = false;
            option.disabled = false;
        });
    }

    if (endSelect) {
        Array.from(endSelect.options).forEach(function (option) {
            option.hidden = false;
            option.disabled = false;
        });
    }
}


function selectFirstAvailableOption(selectElement) {
    if (!selectElement) {
        return;
    }

    const currentOption =
        selectElement.options[selectElement.selectedIndex];

    if (currentOption && !currentOption.disabled) {
        return;
    }

    for (let i = 0; i < selectElement.options.length; i++) {
        if (!selectElement.options[i].disabled) {
            selectElement.selectedIndex = i;
            return;
        }
    }
}


async function updateTimeOptions() {
    const roleInput = document.getElementById("role_select");
    const selectedRole = roleInput ? roleInput.value : "值班";

    if (selectedRole !== "值班") {
        return;
    }

    const dateInput =
        document.querySelector("input[name='signup_date']");

    const selectedDate = dateInput ? dateInput.value : "";

    let dutyStartMinutes = 10 * 60; // 默认 10:00am

    if (selectedDate) {
        try {
            const response = await fetch(
                "/volunteer/day_info?date=" +
                encodeURIComponent(selectedDate)
            );

            const data = await response.json();

            if (data.duty_start) {
                const parsed =
                    parseTimeToMinutes(data.duty_start);

                if (parsed !== null) {
                    dutyStartMinutes = parsed;
                }
            }
        } catch (error) {
            console.warn(
                "读取当天值班时间失败，使用默认 10:00am。",
                error
            );
        }
    }

    applyTimeFilter(dutyStartMinutes);
}


function applyTimeFilter(dutyStartMinutes) {
    const startSelect = document.getElementById("start_time");
    const endSelect = document.getElementById("end_time");

    if (!startSelect || !endSelect) {
        return;
    }

    resetAllTimeOptions();

    const today = isSignupDateToday();
    const currentMinutes = getCurrentRoundedTimeMinutes();

    Array.from(startSelect.options).forEach(function (option) {
        const optionMinutes =
            parseTimeToMinutes(option.value);

        let shouldHide = false;

        if (
            optionMinutes !== null &&
            optionMinutes < dutyStartMinutes
        ) {
            shouldHide = true;
        }

        if (
            today &&
            optionMinutes !== null &&
            optionMinutes < currentMinutes
        ) {
            shouldHide = true;
        }

        option.hidden = shouldHide;
        option.disabled = shouldHide;
    });

    selectFirstAvailableOption(startSelect);
    updateEndTimeOptions();
}


function updateEndTimeOptions() {
    const startSelect = document.getElementById("start_time");
    const endSelect = document.getElementById("end_time");

    if (!startSelect || !endSelect) {
        return;
    }

    const startMinutes =
        parseTimeToMinutes(startSelect.value);

    Array.from(endSelect.options).forEach(function (option) {
        const endMinutes =
            parseTimeToMinutes(option.value);

        const shouldHide =
            startMinutes !== null &&
            endMinutes !== null &&
            endMinutes <= startMinutes;

        option.hidden = shouldHide;
        option.disabled = shouldHide;
    });

    selectFirstAvailableOption(endSelect);
}


/* =========================================================
   报名确认
   ========================================================= */

async function openSignupConfirm(event) {
    if (event) {
        event.preventDefault();
    }

    if (document.getElementById("daily_signup_form").dataset.volBusy) {
        return false;
    }

    const keywordInput = document.getElementById("keyword");
    const branchInput = document.getElementById("branch");
    const roleInput = document.getElementById("role_select");
    const dateInput =
        document.querySelector("input[name='signup_date']");

    const keyword = keywordInput
        ? keywordInput.value.trim()
        : "";

    const branch = branchInput
        ? branchInput.value
        : "CHE";

    const role = roleInput
        ? roleInput.value
        : "值班";

    const signupDate = dateInput
        ? dateInput.value
        : "";

    if (!keyword) {
        alert(SIGNUP_ZH ? "请输入义工编号、姓名或电话。" : "Enter a volunteer number, name or phone number.");
        keywordInput?.focus();
        return false;
    }

    if (!signupDate) {
        alert(SIGNUP_ZH ? "请选择报名日期。" : "Choose a signup date.");
        dateInput?.focus();
        return false;
    }

    let volunteerText =
        currentVolunteerText || keyword;

    try {
        const response = await fetch(
            "/volunteer/query_volunteer" +
            "?keyword=" + encodeURIComponent(keyword) +
            "&branch=" + encodeURIComponent(branch)
        );

        const data = await response.json();

        if (data.ok) {
            volunteerText =
                `${data.volunteer_id}　${data.name}`;

            currentVolunteerText = volunteerText;
        }
    } catch (error) {
        console.warn("查询义工资料失败：", error);
    }

    // 日期资料只用于确认弹窗，沿用服务器现有佛日规则。
    const weekday = "星期" + "日一二三四五六"[new Date(signupDate + "T00:00:00Z").getUTCDay()];
    const escapeDateText = value => String(value || "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
    let lunarHtml = "";
    try {
        const response = await fetch("/volunteer/day_info?date=" + encodeURIComponent(signupDate), {cache:"no-store"});
        if (!response.ok) throw new Error("day_info unavailable");
        const info = await response.json();
        if (!info.ok) throw new Error("day_info invalid");
        const lunar = String(info.lunar_text || "");
        const names = Array.isArray(info.special_names) ? info.special_names.filter(Boolean) : [];
        if (info.template_type === "lunar_1_15" && !names.length) names.push(lunar.includes("十五") ? "十五" : lunar.includes("初一") ? "初一" : "初一 / 十五");
        if (lunar) lunarHtml += `<br><span style="font-size:0.85em;color:#8b5a2b;">🌙 ${escapeDateText(lunar.startsWith("农历") ? lunar : "农历" + lunar)}</span>`;
        if (names.length) lunarHtml += `<br><span style="font-size:0.85em;color:#b91c1c;font-weight:bold;">🪷 ${escapeDateText(names.join("、"))}</span>`;
    } catch (error) {
        lunarHtml = '<br><span style="font-size:0.75em;color:#777;">农历资料暂时无法读取</span>';
    }
    if (dateInput.value !== signupDate) return false;

    let confirmHtml = `
        <p>
            <b>${SIGNUP_ZH ? "义工" : "Volunteer"}</b><br>
            ${escapeDateText(volunteerText)}
        </p>

        <p>
            <b>${SIGNUP_ZH ? "日期" : "Date"}</b><br>
            ${signupDate}　<span style="color:#b91c1c;font-weight:bold;font-size:0.85em;">${weekday}</span>${lunarHtml}
        </p>

        <p>
            <b>${SIGNUP_ZH ? "岗位" : "Role"}</b><br>
            ${escapeDateText(SIGNUP_ZH ? role : ({"值班":"Duty","卫生":"Cleaning","佛台":"Altar","膳食":"Meal Team","素食结缘":"Vegetarian meal"}[role] || role))}
        </p>
    `;

    if (role === "供台") {
        const supplyTaskInput =
            document.getElementById("supply_task");

        const supplyTask =
            supplyTaskInput ? supplyTaskInput.value : "";

        if (!supplyTask) {
            alert("请选择设供台或收供台。");
            return false;
        }

        const supplyTaskLabel =
            supplyTask === "setup"
                ? "设供台"
                : "收供台";

        confirmHtml += `
            <p>
                <b>供台工作：</b><br>
                ${supplyTaskLabel}
            </p>
        `;
    }

    if (role === "值班") {
        const startSelect =
            document.getElementById("start_time");

        const endSelect =
            document.getElementById("end_time");

        const startTime =
            startSelect ? startSelect.value : "";

        const endTime =
            endSelect ? endSelect.value : "";

        if (
            !startTime ||
            !endTime ||
            parseTimeToMinutes(endTime) <=
            parseTimeToMinutes(startTime)
        ) {
            alert(SIGNUP_ZH ? "请选择正确的开始时间和结束时间。" : "Choose a valid start and end time.");
            return false;
        }

        confirmHtml += `
            <p>
                <b>${SIGNUP_ZH ? "时间" : "Time"}</b><br>
                ${startTime} ～ ${endTime}
            </p>
        `;
    }

    const confirmContent =
        document.getElementById("confirm_content");

    const confirmModal =
        document.getElementById("confirm_modal");

    if (confirmContent) {
        confirmContent.innerHTML = confirmHtml;
    }

    if (confirmModal) {
        confirmModal.style.display = "flex";
    }

    return false;
}


function closeSignupConfirm() {
    const confirmModal =
        document.getElementById("confirm_modal");

    if (confirmModal) {
        confirmModal.style.display = "none";
    }
}


function submitSignupForm() {
    if (document.getElementById("daily_signup_form").dataset.volBusy) {
        return;
    }

    const form =
        document.getElementById("daily_signup_form");

    if (!form) {
        alert("找不到报名表单，请刷新页面后再试。");
        return;
    }

    form.dataset.volConfirmed = 'true';
    document.getElementById("dailySignupSubmit").click();
    delete form.dataset.volConfirmed;
}


/* =========================================================
   义工查询
   ========================================================= */

function lookupVolunteer() {
    clearTimeout(lookupTimer);

    lookupTimer = setTimeout(async function () {
        const keywordInput =
            document.getElementById("keyword");

        const branchInput =
            document.getElementById("branch");

        const resultBox =
            document.getElementById(
                "volunteer_lookup_result"
            );

        if (!keywordInput || !resultBox) {
            return;
        }

        const keyword = keywordInput.value.trim();
        const branch = branchInput
            ? branchInput.value
            : "CHE";

        currentVolunteerText = "";

        if (!keyword) {
            resultBox.innerHTML = "";
            return;
        }

        resultBox.innerHTML = "🔎 查询中...";

        try {
            const response = await fetch(
                "/volunteer/query_volunteer" +
                "?keyword=" + encodeURIComponent(keyword) +
                "&branch=" + encodeURIComponent(branch)
            );

            const data = await response.json();

            if (data.ok) {
                currentVolunteerText =
                    `${data.volunteer_id}　${data.name}`;

                resultBox.innerHTML = `
                    <span style="
                        color:green;
                        font-weight:bold;
                    ">
                        ✅ ${currentVolunteerText}
                    </span>
                `;
            } else {
                resultBox.innerHTML = `
                    <span style="
                        color:#c0392b;
                        font-weight:bold;
                    ">
                        ⚠️ ${data.message}
                    </span>
                `;
            }
        } catch (error) {
            resultBox.innerHTML = `
                <span style="
                    color:#c0392b;
                    font-weight:bold;
                ">
                    ⚠️ 查询失败
                </span>
            `;
        }
    }, 400);
}


/* =========================================================
   分会按钮
   ========================================================= */

function toggleBranch() {
    const button =
        document.getElementById("branch_btn");

    const branchInput =
        document.getElementById("branch");

    if (!button || !branchInput) {
        return;
    }

    if (branchInput.value === "CHE") {
        branchInput.value = "STW";
        button.innerText = "STW";
        button.style.background = "#dc3545";
    } else {
        branchInput.value = "CHE";
        button.innerText = "CHE";
        button.style.background = "#28a745";
    }

    currentVolunteerText = "";
    lookupVolunteer();
}


/* =========================================================
   展开每日报名
   ========================================================= */

function showDailySignup() {
    const signupBox =
        document.getElementById("daily_signup_box");

    if (!signupBox) {
        return;
    }

    signupBox.style.display = "block";

    signupBox.scrollIntoView({block: "start"});
}


/* 卫生报名截止：始终以服务器的马来西亚时间及佛日类型为准。 */
let cleaningCheckSequence = 0;

async function updateCleaningSignupAvailability() {
    const button = document.getElementById("cleaning_role_button");
    const dateInput = document.querySelector("input[name='signup_date']");
    if (!button || !dateInput || !dateInput.value) return;

    const sequence = ++cleaningCheckSequence;
    const selectedDate = dateInput.value;
    try {
        const response = await fetch(
            "/volunteer/day_info?date=" + encodeURIComponent(selectedDate),
            { cache: "no-store" }
        );
        if (!response.ok) throw new Error("day_info unavailable");
        const data = await response.json();
        if (sequence !== cleaningCheckSequence || dateInput.value !== selectedDate) return;
        if (!data.ok || typeof data.cleaning_signup_open !== "boolean") return;

        button.style.display = data.cleaning_signup_open ? "" : "none";
        button.disabled = !data.cleaning_signup_open;

        const roleInput = document.getElementById("role_select");
        if (!data.cleaning_signup_open && roleInput?.value === "卫生") {
            const dutyButton = document.querySelector('.choice-btn[data-role="值班"]');
            if (dutyButton) selectRole(dutyButton);
        }
    } catch (error) {
        console.warn("卫生报名开放状态暂时无法更新：", error);
        // 网络异常时不改变现有显示；提交时后端仍会验证。
    }
}

/* =========================================================
   页面初始化
   ========================================================= */

document.addEventListener("DOMContentLoaded", function () {
    const roleInput =
        document.getElementById("role_select");

    const dateInput =
        document.querySelector(
            "input[name='signup_date']"
        );

    const startSelect =
        document.getElementById("start_time");

    const keywordInput =
        document.getElementById("keyword");

    const selectedRole =
        roleInput?.value || "值班";

    setDefaultDutyTimes();
    updateRoleUI(selectedRole);
    updateCleaningSignupAvailability();
    setInterval(updateCleaningSignupAvailability, 30000);

    if (dateInput) {
        dateInput.addEventListener(
            "change",
            function () {
                setDefaultDutyTimes();
                updateCleaningSignupAvailability();

                if (
                    document.getElementById(
                        "role_select"
                    )?.value === "值班"
                ) {
                    updateTimeOptions();
                }
            }
        );
    }

    if (startSelect) {
        startSelect.addEventListener(
            "change",
            updateEndTimeOptions
        );
    }

    if (keywordInput) {
        keywordInput.addEventListener(
            "input",
            lookupVolunteer
        );
    }
});
</script>

</body>
</html>
"""


VOLUNTEER_PREBOOK_HTML = """
<!doctype html>
<html lang="{{ 'zh' if zh else 'en' }}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<link rel="stylesheet" href="/static/css/volunteer-actions.css">
<script defer src="/static/js/volunteer-actions.js"></script>
<title>多日报名</title>

<link rel="stylesheet"
      href="{{ url_for('static', filename='css/toolbox.css') }}">

<style>
.prebook-role-grid{display:grid;grid-template-columns:1fr 1fr;gap:14px;}
.prebook-role{position:relative;display:block;cursor:pointer;min-width:0;}
.prebook-role input{position:absolute;opacity:0;width:1px;height:1px;}
.prebook-role span{display:block;text-align:center;padding:18px 8px;border:2px solid;border-radius:14px;font-size:26px;font-weight:bold;}
.prebook-role.duty span{color:#15803d;background:#f0fdf4;border-color:#86efac;}
.prebook-role.cleaning span{color:#1d4ed8;background:#eff6ff;border-color:#93c5fd;}
.prebook-role.duty input:checked + span{background:#15803d;color:white;border-color:#15803d;}
.prebook-role.cleaning input:checked + span{background:#2563eb;color:white;border-color:#2563eb;}
.prebook-role input:checked + span::before{content:"✓ ";}
.prebook-role input:focus-visible + span{outline:3px solid #111827;outline-offset:3px;}

.prebook-wrap{
    max-width:900px;
    margin:auto;
    padding:20px;
}

.prebook-card{
    margin-top:20px;
}

.calendar{
    display:grid;
    grid-template-columns:repeat(7, 1fr);
    gap:10px;
    margin:15px 0;
}

.week-title{
    text-align:center;
    font-weight:bold;
    font-size:22px;
    color:#555;
}

.day-card{
    display:block;
    text-align:center;
    border:2px solid #d1d5db;
    border-radius:14px;
    padding:16px 0;
    font-size:28px;
    background:white;
    cursor:pointer;
}

.day-card input{
    display:none;
}

.day-card span{
    display:block;
}

.day-card.lunar{
    background:#fff2a8;
    border-color:#e6c84f;
}

.day-card.festival{
    background:#ffd1d1;
    border-color:#e58a8a;
}

.day-card.checked{
    background:#2563eb;
    color:white;
    border-color:#2563eb;
    font-weight:bold;
}

.empty-day{
    height:60px;
}

.legend{
    display:flex;
    gap:20px;
    margin:15px 0 25px;
    font-size:22px;
    flex-wrap:wrap;
}

.legend-box{
    display:inline-block;
    width:28px;
    height:20px;
    border-radius:6px;
    margin-right:8px;
    vertical-align:middle;
}

.legend-lunar{
    background:#fff2a8;
    border:1px solid #e6c84f;
}

.legend-festival{
    background:#ffd1d1;
    border:1px solid #e58a8a;
}

.branch-search-row{
    display:grid;
    grid-template-columns:110px 1fr;
    gap:12px;
    align-items:center;
}

.branch-toggle-btn{
    height:66px;
    font-size:26px;
    font-weight:bold;
    color:white;
    border:none;
    border-radius:16px;
    cursor:pointer;
}

.month-grid{
    display:grid;
    grid-template-columns:1fr 1fr;
    gap:18px;
}

@media (max-width:700px){
    .month-grid,
    .branch-search-row{
        grid-template-columns:1fr;
    }

    .day-card{
        font-size:24px;
        padding:14px 0;
    }
}
</style>

<script>
const SPECIAL_DAYS = {{ special_days|tojson }};

function updateCalendar() {
    const year = parseInt(document.getElementById("year").value);
    const month = parseInt(document.getElementById("month").value);
    const calendarDays = document.getElementById("calendar-days");

    calendarDays.innerHTML = "";

    if (!year || !month) return;

    const firstDay = new Date(year, month - 1, 1).getDay();
    const lastDate = new Date(year, month, 0).getDate();

    for (let i = 0; i < firstDay; i++) {
        const empty = document.createElement("div");
        empty.className = "empty-day";
        calendarDays.appendChild(empty);
    }

    for (let d = 1; d <= lastDate; d++) {
        const label = document.createElement("label");
        label.className = "day-card";

        if (SPECIAL_DAYS[d] === "lunar") {
            label.classList.add("lunar");
        }

        if (SPECIAL_DAYS[d] === "festival") {
            label.classList.add("festival");
        }

        const input = document.createElement("input");
        input.type = "checkbox";
        input.name = "days";
        input.value = d;

        const span = document.createElement("span");
        span.innerText = d;

        input.addEventListener("change", function () {
            if (input.checked) {
                label.classList.add("checked");
            } else {
                label.classList.remove("checked");
            }
        });

        label.appendChild(input);
        label.appendChild(span);
        calendarDays.appendChild(label);
    }
}

function reloadPrebookPage() {
    const year = document.getElementById("year").value;
    const month = document.getElementById("month").value;
    const keyword = document.getElementById("keyword").value;
    const branch = document.getElementById("multi_branch").value;

    window.location.href =
        "/volunteer/prebook?"
        + "year=" + encodeURIComponent(year)
        + "&month=" + encodeURIComponent(month)
        + "&keyword=" + encodeURIComponent(keyword)
        + "&branch=" + encodeURIComponent(branch);
}

function toggleTimeFields() {
    const role = document.querySelector("input[name='role']:checked").value;

    const startGroup = document.getElementById("start-time-group");
    const endGroup = document.getElementById("end-time-group");

    if (role === "卫生") {
        startGroup.style.display = "none";
        endGroup.style.display = "none";
    } else {
        startGroup.style.display = "block";
        endGroup.style.display = "block";
        updateEndTimes();
    }
}

function updateEndTimes() {
    const start = document.getElementById("start_time");
    const end = document.getElementById("end_time");

    if (!start || !end) return;

    const startIndex = start.selectedIndex;

    for (let i = 0; i < end.options.length; i++) {
        if (i <= startIndex) {
            end.options[i].hidden = true;
            end.options[i].disabled = true;
        } else {
            end.options[i].hidden = false;
            end.options[i].disabled = false;
        }
    }

    if (end.selectedIndex <= startIndex) {
        end.selectedIndex = startIndex + 1;
    }
}

function goMonthlySignupList() {
    const year = document.getElementById("year").value;
    const month = document.getElementById("month").value;

    window.location.href =
        "/volunteer/monthly_signup_list?year=" + year + "&month=" + month;
}

document.addEventListener("DOMContentLoaded", function () {

    updateCalendar();
    toggleTimeFields();

    document.getElementById("year").addEventListener("change", reloadPrebookPage);
    document.getElementById("month").addEventListener("change", reloadPrebookPage);

    const startSelect = document.getElementById("start_time");

    document.querySelectorAll("input[name='role']").forEach(function (input) {
        input.addEventListener("change", toggleTimeFields);
    });

    if (startSelect) {
        startSelect.addEventListener("change", updateEndTimes);
    }
});
</script>

</head>

<body>

<div class="prebook-wrap">

<div class="card prebook-card">

    <h1 class="page-title">📅 多日报名</h1>

    <p class="page-subtitle">
        可一次报名整个月份，减少每天重复填写。
    </p>

    <form method="post" action="/volunteer/prebook" data-vol-submit
          data-vol-records="/volunteer/my_schedule">

        <div class="form-group"><label class="form-label">当前报名义工</label>
            <p style="font-size:24px;color:#176b39;font-weight:bold">{{ login_id }}　{{ login_name }}</p>
            <p>{{ '身份已验证，尚未提交报名。' if zh else 'Identity verified. Signup not submitted yet.' }}</p>
            <input type="hidden" name="keyword" id="keyword" value="{{ login_id }}">
            <input type="hidden" name="branch" id="multi_branch" value="CHE">
        </div>

        <div class="month-grid">

            <div class="form-group">
                <label class="form-label">年份</label>

                <input
                    class="form-input"
                    id="year"
                    name="year"
                    value="{{ default_year }}"
                    required>
            </div>

            <div class="form-group">
                <label class="form-label">月份</label>

                <select
                    class="form-select"
                    id="month"
                    name="month">

                    {% for m in range(1, 13) %}
                    <option value="{{ m }}" {% if m == default_month %}selected{% endif %}>
                        {{ m }}月
                    </option>
                    {% endfor %}

                </select>
            </div>

        </div>

        <div class="divider"></div>

        <h2 class="section-title">选择日期</h2>

        <div class="calendar">
            <div class="week-title">日</div>
            <div class="week-title">一</div>
            <div class="week-title">二</div>
            <div class="week-title">三</div>
            <div class="week-title">四</div>
            <div class="week-title">五</div>
            <div class="week-title">六</div>
        </div>

        <div id="calendar-days" class="calendar"></div>

        <div class="legend">
            <span>
                <span class="legend-box legend-lunar"></span>
                农历初一 / 十五
            </span>

            <span>
                <span class="legend-box legend-festival"></span>
                佛诞日
            </span>
        </div>

        <div class="form-group">
            <label class="form-label">岗位</label>

            <div class="prebook-role-grid" role="group" aria-label="岗位">
                <label class="prebook-role duty">
                    <input type="radio" name="role" value="值班" checked required>
                    <span>🤝 值班</span>
                </label>
                <label class="prebook-role cleaning">
                    <input type="radio" name="role" value="卫生">
                    <span>🧹 卫生</span>
                </label>
            </div>
        </div>

        <div class="form-grid">

            <div class="form-group" id="start-time-group">
                <label class="form-label">
                    开始时间
                    <span class="form-help">值班才需要</span>
                </label>

                <select
                    class="form-select"
                    name="start_time"
                    id="start_time"
                    onchange="updateEndTimes()">

                    {% for t in times %}
                    <option value="{{ t }}">{{ t }}</option>
                    {% endfor %}

                </select>
            </div>

            <div class="form-group" id="end-time-group">
                <label class="form-label">
                    结束时间
                    <span class="form-help">值班才需要</span>
                </label>

                <select
                    class="form-select"
                    name="end_time"
                    id="end_time">

                    {% for t in times %}
                    <option value="{{ t }}">{{ t }}</option>
                    {% endfor %}

                </select>
            </div>

        </div>

        <div class="vol-action-dock">
            <p class="vol-action-status" role="status">{{ '尚未提交' if zh else 'Not submitted yet' }}</p>
            <button
                class="btn-tool btn-green btn-full"
                type="submit">
                {{ '✅ 提交多日报名' if zh else 'Submit multi-day signup' }}
            </button>
        </div>

        <div class="btn-row">
            <button
                class="btn-tool btn-blue btn-full"
                type="button"
                onclick="goMonthlySignupList()">
                📖 查看本月预报名 / 复制 WhatsApp
            </button>

            <a
                class="btn-tool btn-gray btn-full"
                href="/volunteer">
                ⬅ 返回义工首页
            </a>

        </div>

        <div class="vol-action-space"></div>
    </form>

</div>

</div>

<script>
function toggleMultiBranch(){

    const btn = document.getElementById("multi_branch_btn");
    const branch = document.getElementById("multi_branch");

    if(branch.value === "CHE"){
        branch.value = "STW";
        btn.innerText = "STW";
        btn.style.background = "#dc3545";
    }else{
        branch.value = "CHE";
        btn.innerText = "CHE";
        btn.style.background = "#28a745";
    }
}
</script>

</body>
</html>
"""

