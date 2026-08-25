require("dotenv").config();

const {
  Client,
  Events,
  GatewayIntentBits,
  MessageFlags,
} = require("discord.js");

const {
  buildOutputFileName,
  createOutputWorkbook,
  loadRule,
  parseSourceWorkbook,
  transformRecords,
} = require("./rule-engine");
const { buildGachaBanner } = require("./gacha-engine");

const client = new Client({
  intents: [GatewayIntentBits.Guilds],
});

client.once(Events.ClientReady, (readyClient) => {
  console.log(`Bot đã online: ${readyClient.user.tag}`);
});

client.on(Events.InteractionCreate, async (interaction) => {
  if (!interaction.isChatInputCommand()) return;

  console.log("Nhận interaction:", interaction.commandName);

  try {
    if (interaction.commandName === "ping") {
      await interaction.reply({
        content: "Bot Total Football đang hoạt động!",
        flags: MessageFlags.Ephemeral,
      });
      return;
    }

    if (interaction.commandName === "gacha-banner") {
      const topic = interaction.options.getString("topic", true).trim();
      await interaction.deferReply({ flags: MessageFlags.Ephemeral });

      const result = await buildGachaBanner(__dirname, topic);
      const countLines = Object.entries(result.selection.counts)
        .sort((a, b) => Number(b[0]) - Number(a[0]))
        .map(([ovr, count]) => `${ovr}:${count}`)
        .join(" · ");
      const warningText = result.warnings.length
        ? `\n\n⚠️ ${result.warnings.join("\n⚠️ ")}`
        : "";

      await interaction.editReply({
        content: [
          "✅ Đã tạo Gacha Banner.",
          "",
          `**Topic:** ${topic}`,
          `**Loại:** ${result.topicInfo.displayType}`,
          `**Giải:** ${result.topicInfo.league || "Không khóa giải"}`,
          `**Số cầu thủ:** ${result.selection.players.length}`,
          `**Phân bố OVR:** ${countLines}`,
          `**ID config A2:** để trống`,
        ].join("\n") + warningText,
        files: [{ attachment: result.buffer, name: result.fileName }],
      });
      return;
    }

    if (interaction.commandName !== "event-create") return;

    const templateId = interaction.options.getString("template", true);
    const startId = interaction.options.getInteger("start-id", true);
    const uploadedFile = interaction.options.getAttachment("file", true);

    if (!uploadedFile.name.toLowerCase().endsWith(".xlsx")) {
      await interaction.reply({
        content: "❌ File 数值 phải có định dạng `.xlsx`.",
        flags: MessageFlags.Ephemeral,
      });
      return;
    }

    await interaction.deferReply({
      flags: MessageFlags.Ephemeral,
    });

    const rule = loadRule(__dirname, templateId);
    const response = await fetch(uploadedFile.url);
    if (!response.ok) {
      throw new Error(`Không thể tải file từ Discord: HTTP ${response.status}`);
    }

    const inputBuffer = Buffer.from(await response.arrayBuffer());
    const parsed = await parseSourceWorkbook(inputBuffer, rule);
    const transformed = transformRecords(parsed.records, rule, { startId });
    const outputBuffer = await createOutputWorkbook(
      __dirname,
      rule,
      transformed,
    );
    const outputFileName = buildOutputFileName(rule, transformed);

    const paidCount = transformed.filter(
      (record) => record.values.currency_type === -1,
    ).length;
    const freeCount = transformed.length - paidCount;
    const firstId = transformed[0].values.id;
    const lastId = transformed[transformed.length - 1].values.id;

    await interaction.editReply({
      content: [
        "✅ Đã đọc file 数值 và tạo config thành công.",
        "",
        `**Sheet:** ${parsed.worksheetName}`,
        `**Số gift:** ${transformed.length}`,
        `**ID:** ${firstId} → ${lastId}`,
        `**Có giá:** ${paidCount}`,
        `**Free:** ${freeCount}`,
      ].join("\n"),
      files: [
        {
          attachment: Buffer.from(outputBuffer),
          name: outputFileName,
        },
      ],
    });
  } catch (error) {
    console.error("Lỗi xử lý lệnh:", error);

    const content = `❌ Không thể tạo config.\n\nLỗi: ${error.message}`;
    if (interaction.deferred || interaction.replied) {
      await interaction.editReply({ content, files: [] });
    } else {
      await interaction.reply({
        content,
        flags: MessageFlags.Ephemeral,
      });
    }
  }
});

client.login(process.env.DISCORD_TOKEN);
