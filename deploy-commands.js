require("dotenv").config();

const {
  REST,
  Routes,
  SlashCommandBuilder,
} = require("discord.js");

const commands = [
  new SlashCommandBuilder()
    .setName("ping")
    .setDescription("Kiểm tra bot có hoạt động không"),

  new SlashCommandBuilder()
    .setName("event-create")
    .setDescription("Đọc file 数值 và tạo file config Total Football")
    .addStringOption((option) =>
      option
        .setName("template")
        .setDescription("Chọn loại config cần tạo")
        .setRequired(true)
        .addChoices({
          name: "Store Gift Permanent",
          value: "store_gift_permanent",
        }),
    )
    .addIntegerOption((option) =>
      option
        .setName("start-id")
        .setDescription("ID đầu tiên của config, các dòng sau tự tăng")
        .setRequired(true)
        .setMinValue(1),
    )
    .addAttachmentOption((option) =>
      option
        .setName("file")
        .setDescription("Upload trực tiếp file 数值 .xlsx")
        .setRequired(true),
    ),

  new SlashCommandBuilder()
    .setName("gacha-banner")
    .setDescription("Tạo file 数值 Gacha cho mọi nhóm topic trong rule")
    .addStringOption((option) =>
      option
        .setName("topic")
        .setDescription("Tên bất kỳ, ví dụ: 德甲最佳阵容, 年度之星登贝莱, 月度卡池")
        .setRequired(true)
        .setMaxLength(100),
    ),
];

const rest = new REST({ version: "10" }).setToken(
  process.env.DISCORD_TOKEN,
);

async function deployCommands() {
  try {
    console.log("Đang cập nhật slash commands...");

    await rest.put(
      Routes.applicationGuildCommands(
        process.env.APPLICATION_ID,
        process.env.GUILD_ID,
      ),
      { body: commands.map((command) => command.toJSON()) },
    );

    console.log("Đã cập nhật /ping, /event-create và /gacha-banner!");
  } catch (error) {
    console.error("Không thể cập nhật slash commands:", error);
    process.exitCode = 1;
  }
}

deployCommands();
