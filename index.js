#!/usr/bin/env node

const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');
const { program } = require('commander');
const chalk = require('chalk');
const iconv = require('iconv-lite');
const jschardet = require('jschardet');
const { 
  format, 
  parseISO, 
  isValid, 
  isWithinInterval, 
  startOfDay, 
  endOfDay, 
  startOfWeek, 
  endOfWeek, 
  differenceInDays, 
  addDays,
  addWeeks,
  isAfter,
  isBefore
} = require('date-fns');

const DEFAULT_COLUMN_MAPPING = {
  customerName: ['客户名称', '客户名', '客户', '姓名', '客户姓名', '名称'],
  followupDate: ['跟进日期', '联系日期', '沟通日期', '日期', '拜访日期'],
  nextContactDate: ['下次联系', '下次跟进', '计划日期', '计划时间', '下次联系日期', '下次跟进日期'],
  todo: ['待办事项', '待办', '事项'],
  phone: ['电话', '手机', '联系方式', '联系电话', '手机号']
};

const DEFAULT_DATE_FORMATS = [
  {
    name: 'ISO格式 (yyyy-MM-dd)',
    pattern: /^(\d{4})-(\d{1,2})-(\d{1,2})/,
    groups: { year: 1, month: 2, day: 3 }
  },
  {
    name: '中文格式 (yyyy年MM月dd日)',
    pattern: /^(\d{4})年(\d{1,2})月(\d{1,2})日/,
    groups: { year: 1, month: 2, day: 3 }
  },
  {
    name: '点格式 (yyyy.MM.dd)',
    pattern: /^(\d{4})\.(\d{1,2})\.(\d{1,2})/,
    groups: { year: 1, month: 2, day: 3 }
  },
  {
    name: '斜杠格式 (MM/dd/yyyy 或 dd/MM/yyyy)',
    pattern: /^(\d{1,2})\/(\d{1,2})\/(\d{4})/,
    groups: { year: 3, month: 1, day: 2 },
    autoSwap: true
  }
];

program
  .name('followup')
  .description('客户跟进清单生成工具')
  .version('1.2.0');

program
  .command('scan')
  .description('扫描目录中的Excel文件并生成跟进清单')
  .argument('<directory>', '存放客户联系记录文件的目录')
  .option('-d, --days <number>', '休眠客户判定天数（默认30天）', parseInt)
  .option('-w, --week-offset <number>', '周偏移量（0为当前周，1为下周，默认0）', parseInt)
  .option('-o, --output <file>', '输出结果到指定文件（支持.txt, .json）')
  .option('-e, --exclude <pattern...>', '跳过指定目录或文件模式（如 "*.tmp.xlsx" "历史备份/*"）')
  .option('-c, --config <file>', '使用指定配置文件（默认使用 followup.config.json）')
  .action((directory, options) => {
    const config = {
      dormancyDays: options.days || 30,
      weekOffset: options.weekOffset || 0,
      outputFile: options.output,
      excludePatterns: options.exclude || [],
      configFile: options.config
    };
    runScan(directory, config);
  });

program
  .command('generate')
  .description('生成模拟客户联系数据用于测试')
  .argument('<output-directory>', '输出目录')
  .option('-f, --files <number>', '生成的文件数量（默认3）', parseInt)
  .option('-c, --customers <number>', '每个文件的客户数量（默认5）', parseInt)
  .action((outputDirectory, options) => {
    const config = {
      fileCount: options.files || 3,
      customersPerFile: options.customers || 5
    };
    generateMockData(outputDirectory, config);
  });

program
  .command('init-config')
  .description('初始化配置文件模板')
  .argument('[output-file]', '输出文件路径（默认 followup.config.json）')
  .action((outputFile) => {
    initConfig(outputFile || 'followup.config.json');
  });

program.parse();

function loadConfig(configFile) {
  let columnMapping = { ...DEFAULT_COLUMN_MAPPING };
  let dateFormats = [...DEFAULT_DATE_FORMATS];
  
  const possibleConfigFiles = [
    configFile,
    'followup.config.json',
    path.join(process.cwd(), 'followup.config.json'),
    path.join(process.cwd(), '.followuprc.json')
  ];
  
  for (const cfgFile of possibleConfigFiles) {
    if (cfgFile && fs.existsSync(cfgFile)) {
      try {
        const content = fs.readFileSync(cfgFile, 'utf8');
        const userConfig = JSON.parse(content);
        
        if (userConfig.columnMapping) {
          columnMapping = { ...DEFAULT_COLUMN_MAPPING };
          for (const key in userConfig.columnMapping) {
            if (Array.isArray(userConfig.columnMapping[key])) {
              columnMapping[key] = userConfig.columnMapping[key];
            }
          }
        }
        
        if (userConfig.dateFormats && Array.isArray(userConfig.dateFormats)) {
          dateFormats = userConfig.dateFormats.map(df => {
            if (df.pattern && typeof df.pattern === 'string') {
              return {
                ...df,
                pattern: new RegExp(df.pattern)
              };
            }
            return df;
          });
        }
        
        console.log(chalk.green(`✅ 已加载配置文件: ${cfgFile}`));
        return { columnMapping, dateFormats };
      } catch (error) {
        console.log(chalk.yellow(`⚠️ 解析配置文件失败: ${error.message}，使用默认配置`));
        return { columnMapping, dateFormats };
      }
    }
  }
  
  return { columnMapping, dateFormats };
}

function initConfig(outputFile) {
  const template = {
    comment: '客户跟进工具配置文件',
    columnMapping: {
      customerName: ['客户名称', '客户名', '客户', '姓名', '客户姓名', '名称'],
      followupDate: ['跟进日期', '联系日期', '沟通日期', '日期', '拜访日期'],
      nextContactDate: ['下次联系', '下次跟进', '计划日期', '计划时间', '下次联系日期', '下次跟进日期'],
      todo: ['待办事项', '待办', '事项'],
      phone: ['电话', '手机', '联系方式', '联系电话', '手机号']
    },
    dateFormats: [
      {
        name: 'ISO格式 (yyyy-MM-dd)',
        pattern: '^(\\d{4})-(\\d{1,2})-(\\d{1,2})',
        groups: { year: 1, month: 2, day: 3 }
      },
      {
        name: '中文格式 (yyyy年MM月dd日)',
        pattern: '^(\\d{4})年(\\d{1,2})月(\\d{1,2})日',
        groups: { year: 1, month: 2, day: 3 }
      },
      {
        name: '斜杠格式 (MM/dd/yyyy 或 dd/MM/yyyy)',
        pattern: '^(\\d{1,2})\\/(\\d{1,2})\\/(\\d{4})',
        groups: { year: 3, month: 1, day: 2 },
        autoSwap: true,
        description: 'autoSwap: 如果month>12则交换month和day'
      }
    ],
    example: {
      columnMapping: {
        customerName: ['Client Name', 'Account Name', '公司名称', '企业名称'],
        followupDate: ['Last Contact', '上次联系时间'],
        nextContactDate: ['Next Follow-up', '下次跟进日期'],
        todo: ['Task', 'Action Item', '需要跟进事项'],
        phone: ['Mobile', 'Contact Number']
      },
      dateFormats: [
        {
          name: '短日期格式 (dd-MM-yyyy)',
          pattern: '^(\\d{1,2})-(\\d{1,2})-(\\d{4})',
          groups: { year: 3, month: 2, day: 1 }
        }
      ]
    }
  };
  
  if (fs.existsSync(outputFile)) {
    console.log(chalk.red(`❌ 文件已存在: ${outputFile}`));
    return;
  }
  
  fs.writeFileSync(outputFile, JSON.stringify(template, null, 2), 'utf8');
  console.log(chalk.green(`✅ 配置文件已创建: ${outputFile}`));
  console.log(chalk.gray('\n请根据需要修改 columnMapping 和 dateFormats 部分。'));
}

function matchesExcludePattern(filePath, excludePatterns) {
  if (!excludePatterns || excludePatterns.length === 0) return false;
  
  const normalizedPath = filePath.replace(/\\/g, '/');
  
  for (const pattern of excludePatterns) {
    const regexPattern = pattern
      .replace(/\./g, '\\.')
      .replace(/\*/g, '.*')
      .replace(/\?/g, '.');
    
    const regex = new RegExp(`^${regexPattern}$|/${regexPattern}$`);
    
    if (regex.test(normalizedPath)) {
      return true;
    }
  }
  
  return false;
}

function runScan(directory, config) {
  const parseErrors = [];
  const outputLines = [];
  const { columnMapping, dateFormats } = loadConfig(config.configFile);
  
  const log = (msg) => {
    console.log(msg);
    outputLines.push(msg.replace(/\x1b\[[0-9;]*m/g, ''));
  };

  log(chalk.blue('\n🔍 开始扫描客户联系记录...\n'));
  log(chalk.gray(`配置：休眠判定=${config.dormancyDays}天，周偏移=${config.weekOffset}\n`));

  if (config.excludePatterns.length > 0) {
    log(chalk.gray(`排除模式: ${config.excludePatterns.join(', ')}\n`));
  }

  const excelFiles = findExcelFiles(directory, config.excludePatterns);
  if (excelFiles.length === 0) {
    log(chalk.yellow('❌ 未找到任何Excel文件'));
    return;
  }

  log(chalk.green(`✅ 找到 ${excelFiles.length} 个Excel文件\n`));

  const allRecords = [];
  excelFiles.forEach(file => {
    const result = parseExcelFile(file, columnMapping, dateFormats);
    allRecords.push(...result.records);
    if (result.error) {
      parseErrors.push({
        file: path.basename(file),
        error: result.error,
        isEncrypted: result.isEncrypted
      });
    }
  });

  if (allRecords.length === 0) {
    log(chalk.yellow('❌ 未提取到任何客户记录'));
    if (parseErrors.length > 0) {
      printParseErrors(parseErrors, log);
    }
    return;
  }

  log(chalk.green(`✅ 共提取 ${allRecords.length} 条联系记录\n`));

  const customerData = aggregateCustomerData(allRecords);
  const today = new Date();
  const weekStart = addWeeks(startOfWeek(today, { weekStartsOn: 1 }), config.weekOffset);
  const weekEnd = endOfWeek(weekStart, { weekStartsOn: 1 });

  log(chalk.bold.blue(`\n📅 ${format(weekStart, 'yyyy年MM月dd日')} - ${format(weekEnd, 'yyyy年MM月dd日')} 跟进清单`));
  log(chalk.gray('='.repeat(80)));

  const followupList = generateFollowupList(customerData, weekStart, weekEnd, config.dormancyDays, today);
  
  if (followupList.length === 0) {
    log(chalk.yellow('\n📭 本周没有需要跟进的客户\n'));
  } else {
    printFollowupList(followupList, log);
  }

  const allDormant = findDormantCustomers(customerData, config.dormancyDays, today);
  
  if (allDormant.length > 0) {
    log(chalk.bold.red(`\n⚠️ 休眠客户（超过${config.dormancyDays}天未联系，共${allDormant.length}个）`));
    log(chalk.gray('='.repeat(80)));
    printDormantList(allDormant, config.dormancyDays, log);
  } else {
    log(chalk.green('\n✅ 无休眠客户\n'));
  }

  if (parseErrors.length > 0) {
    printParseErrors(parseErrors, log);
  }

  if (config.outputFile) {
    saveOutput(config.outputFile, outputLines, followupList, allDormant);
    log(chalk.green(`\n💾 结果已保存到: ${config.outputFile}`));
  }
}

function findExcelFiles(directory, excludePatterns) {
  const files = [];
  
  function scanDir(dir) {
    const items = fs.readdirSync(dir, { withFileTypes: true });
    items.forEach(item => {
      const fullPath = path.join(dir, item.name);
      
      if (matchesExcludePattern(fullPath, excludePatterns)) {
        return;
      }
      
      if (item.isDirectory()) {
        scanDir(fullPath);
      } else if (item.isFile()) {
        const ext = path.extname(item.name).toLowerCase();
        if (['.xlsx', '.xls', '.xlsm', '.csv'].includes(ext)) {
          files.push(fullPath);
        }
      }
    });
  }
  
  if (fs.existsSync(directory)) {
    scanDir(directory);
  }
  
  return files;
}

function parseExcelFile(filePath, columnMapping, dateFormats) {
  const records = [];
  const ext = path.extname(filePath).toLowerCase();
  
  try {
    let workbook;
    if (ext === '.csv') {
      const buffer = fs.readFileSync(filePath);
      const detected = jschardet.detect(buffer);
      let encoding = detected && detected.encoding ? detected.encoding : 'UTF-8';
      
      if (encoding.toLowerCase().includes('gb') || encoding.toLowerCase() === 'cp936') {
        encoding = 'GBK';
      }
      
      const content = iconv.decode(buffer, encoding);
      workbook = XLSX.read(content, { type: 'string' });
    } else {
      const buffer = fs.readFileSync(filePath);
      workbook = XLSX.read(buffer, { type: 'buffer' });
    }

    workbook.SheetNames.forEach(sheetName => {
      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
      
      if (jsonData.length > 1) {
        const headers = normalizeHeaders(jsonData[0]);
        const customerNameIndex = findHeaderIndex(headers, columnMapping.customerName);
        const followupDateIndex = findHeaderIndex(headers, columnMapping.followupDate);
        const nextContactIndex = findHeaderIndex(headers, columnMapping.nextContactDate);
        const todoIndex = findHeaderIndex(headers, columnMapping.todo);
        const phoneIndex = findHeaderIndex(headers, columnMapping.phone);
        
        for (let i = 1; i < jsonData.length; i++) {
          const row = jsonData[i];
          if (!row || row.length === 0) continue;
          
          const customerName = String(row[customerNameIndex] || '').trim();
          if (!customerName) continue;
          
          const record = {
            customerName,
            sourceFile: path.basename(filePath),
            sourceSheet: sheetName,
            phone: String(row[phoneIndex] || '').trim()
          };
          
          if (followupDateIndex !== -1 && row[followupDateIndex]) {
            const dateVal = row[followupDateIndex];
            const parsedDate = parseDateValue(dateVal, dateFormats);
            if (parsedDate) {
              record.followupDate = parsedDate;
            }
          }
          
          if (nextContactIndex !== -1 && row[nextContactIndex]) {
            const dateVal = row[nextContactIndex];
            const parsedDate = parseDateValue(dateVal, dateFormats);
            if (parsedDate) {
              record.nextContactDate = parsedDate;
            }
          }
          
          if (todoIndex !== -1 && row[todoIndex]) {
            record.todo = String(row[todoIndex]).trim();
          }
          
          records.push(record);
        }
      }
    });
    
    return { records, error: null, isEncrypted: false };
  } catch (error) {
    const errorMsg = error.message || '';
    const isEncrypted = 
      errorMsg.includes('encrypted') || 
      errorMsg.includes('password') ||
      errorMsg.includes('加密') ||
      errorMsg.includes('corrupt') ||
      (errorMsg.includes('file') && errorMsg.includes('format'));
    
    if (isEncrypted) {
      return { 
        records, 
        error: '文件已加密或格式损坏，需要密码才能打开',
        isEncrypted: true 
      };
    }
    
    return { records, error: errorMsg, isEncrypted: false };
  }
}

function normalizeHeaders(headers) {
  if (!headers) return [];
  return headers.map(h => h ? String(h).trim() : '');
}

function findHeaderIndex(headers, keywords) {
  for (let i = 0; i < headers.length; i++) {
    const header = headers[i].toLowerCase();
    for (const keyword of keywords) {
      if (header.includes(keyword.toLowerCase())) {
        return i;
      }
    }
  }
  return -1;
}

function parseDateValue(value, dateFormats) {
  if (!value) return null;
  
  if (value instanceof Date) {
    return isValid(value) ? value : null;
  }
  
  if (typeof value === 'number') {
    if (value > 0) {
      const date = XLSX.SSF.parse_date_code(value);
      if (date) {
        return new Date(date.y, date.m, date.d);
      }
    }
  }
  
  if (typeof value === 'string') {
    value = value.trim();
    
    if (dateFormats && Array.isArray(dateFormats)) {
      for (const fmt of dateFormats) {
        if (!fmt.pattern || !fmt.groups) continue;
        
        let match;
        if (fmt.pattern instanceof RegExp) {
          match = value.match(fmt.pattern);
        } else if (typeof fmt.pattern === 'string') {
          match = value.match(new RegExp(fmt.pattern));
        }
        
        if (match) {
          let year = parseInt(match[fmt.groups.year]);
          let month = parseInt(match[fmt.groups.month]);
          let day = parseInt(match[fmt.groups.day]);
          
          if (fmt.autoSwap) {
            if (month > 12 && day <= 12) {
              const temp = month;
              month = day;
              day = temp;
            }
          }
          
          const date = new Date(year, month - 1, day);
          if (isValid(date)) {
            return date;
          }
        }
      }
    }
  }
  
  return null;
}

function aggregateCustomerData(records) {
  const customerMap = new Map();
  const today = startOfDay(new Date());
  
  records.forEach(record => {
    const key = record.customerName;
    if (!customerMap.has(key)) {
      customerMap.set(key, {
        name: record.customerName,
        phone: record.phone,
        latestFollowupDate: null,
        nextContactDate: null,
        allNextContactDates: [],
        todos: [],
        sources: []
      });
    }
    
    const customer = customerMap.get(key);
    
    if (!customer.phone && record.phone) {
      customer.phone = record.phone;
    }
    
    if (record.followupDate) {
      if (!customer.latestFollowupDate || isAfter(record.followupDate, customer.latestFollowupDate)) {
        customer.latestFollowupDate = record.followupDate;
      }
    }
    
    if (record.nextContactDate) {
      customer.allNextContactDates.push(record.nextContactDate);
    }
    
    if (record.todo && !customer.todos.includes(record.todo)) {
      customer.todos.push(record.todo);
    }
    
    const source = `${record.sourceFile} > ${record.sourceSheet}`;
    if (!customer.sources.includes(source)) {
      customer.sources.push(source);
    }
  });
  
  customerMap.forEach(customer => {
    if (customer.allNextContactDates.length > 0) {
      const futureDates = customer.allNextContactDates.filter(d => !isBefore(d, today));
      const pastDates = customer.allNextContactDates.filter(d => isBefore(d, today));
      
      if (futureDates.length > 0) {
        customer.nextContactDate = futureDates.reduce((a, b) => isBefore(a, b) ? a : b);
      } else if (pastDates.length > 0) {
        customer.nextContactDate = pastDates.reduce((a, b) => isAfter(a, b) ? a : b);
      }
    }
  });
  
  return Array.from(customerMap.values());
}

function generateFollowupList(customers, weekStart, weekEnd, dormancyDays, today) {
  const followupList = [];
  const todayStart = startOfDay(today);
  
  customers.forEach(customer => {
    let urgency = 0;
    let reason = [];
    let isDormant = false;
    let overdueDays = 0;
    let dormantOverdueDays = 0;
    let noFollowupRecord = false;
    let hasThisWeekPlan = false;
    let contactOverdueDays = 0;
    
    if (customer.latestFollowupDate) {
      const daysSinceFollowup = differenceInDays(today, customer.latestFollowupDate);
      if (daysSinceFollowup > dormancyDays) {
        isDormant = true;
        dormantOverdueDays = daysSinceFollowup - dormancyDays;
        reason.push(`休眠客户（${daysSinceFollowup}天未联系）`);
      }
    } else {
      isDormant = true;
      noFollowupRecord = true;
      reason.push('休眠客户（无联系记录）');
    }
    
    if (customer.nextContactDate) {
      const nextDate = startOfDay(customer.nextContactDate);
      const ws = startOfDay(weekStart);
      const we = endOfDay(weekEnd);
      
      if (isWithinInterval(nextDate, { start: ws, end: we })) {
        hasThisWeekPlan = true;
        reason.push('本周计划联系');
      }
      
      if (isBefore(nextDate, todayStart)) {
        contactOverdueDays = differenceInDays(todayStart, nextDate);
        reason.push(`计划联系日期已过${contactOverdueDays}天`);
      }
    }
    
    urgency = 0;
    if (noFollowupRecord) {
      urgency += 10000;
      if (customer.latestFollowupDate) {
        const daysSinceFollowup = differenceInDays(today, customer.latestFollowupDate);
        const dormantOverdue = Math.max(0, daysSinceFollowup - dormancyDays);
        urgency += dormantOverdue * 10;
      }
    }
    
    if (isDormant) {
      urgency += dormantOverdueDays * 10;
      if (hasThisWeekPlan) {
        urgency += 10;
      }
      urgency += contactOverdueDays * 5;
    } else {
      urgency += dormantOverdueDays * 10;
      if (hasThisWeekPlan) {
        urgency += 100;
      }
      urgency += contactOverdueDays * 20;
    }
    
    if (isDormant || hasThisWeekPlan || contactOverdueDays > 0) {
      followupList.push({
        ...customer,
        urgency,
        reasons: reason,
        isDormant,
        noFollowupRecord,
        dormantOverdueDays,
        hasThisWeekPlan,
        contactOverdueDays,
        overdueDays: contactOverdueDays
      });
    }
  });
  
  followupList.sort((a, b) => {
    if (b.urgency !== a.urgency) {
      return b.urgency - a.urgency;
    }
    return a.name.localeCompare(b.name, 'zh-CN');
  });
  
  return followupList;
}

function findDormantCustomers(customers, dormancyDays, today) {
  return customers.filter(customer => {
    if (!customer.latestFollowupDate) return true;
    const daysSince = differenceInDays(today, customer.latestFollowupDate);
    return daysSince > dormancyDays;
  }).sort((a, b) => {
    const daysA = a.latestFollowupDate ? differenceInDays(today, a.latestFollowupDate) : Infinity;
    const daysB = b.latestFollowupDate ? differenceInDays(today, b.latestFollowupDate) : Infinity;
    return daysB - daysA;
  });
}

function printFollowupList(list, log) {
  list.forEach((item, index) => {
    const statusColor = item.isDormant ? chalk.red : chalk.yellow;
    const number = String(index + 1).padStart(2, '0');
    
    log(`\n${chalk.bold(`[${number}]`)} ${chalk.bold.blue(item.name)} ${item.phone ? chalk.gray(`(${item.phone})`) : ''} ${chalk.gray(`[优先级: ${item.urgency}]`)}`);
    log(`   ${statusColor('⚠️ 优先级原因: ' + item.reasons.join(', '))}`);
    
    if (item.latestFollowupDate) {
      log(`   ${chalk.gray('📝 最新跟进: ')}${format(item.latestFollowupDate, 'yyyy-MM-dd')}`);
    }
    
    if (item.nextContactDate) {
      const nextDateFormatted = format(item.nextContactDate, 'yyyy-MM-dd');
      const today = startOfDay(new Date());
      if (isBefore(item.nextContactDate, today)) {
        log(`   ${chalk.red('📅 下次联系: ' + nextDateFormatted + ' (已过期)')}`);
      } else {
        log(`   ${chalk.green('📅 下次联系: ' + nextDateFormatted)}`);
      }
    }
    
    if (item.todos.length > 0) {
      log(`   ${chalk.cyan('📋 待办事项:')}`);
      item.todos.forEach((todo, i) => {
        log(`      ${i + 1}. ${todo}`);
      });
    }
    
    log(`   ${chalk.gray('📁 来源: ' + item.sources.join(', '))}`);
  });
  log('');
}

function printDormantList(list, dormancyDays, log) {
  const today = new Date();
  
  list.forEach((item, index) => {
    const number = String(index + 1).padStart(2, '0');
    let daysSince = '无记录';
    
    if (item.latestFollowupDate) {
      const days = differenceInDays(today, item.latestFollowupDate);
      daysSince = `${days}天前`;
    }
    
    log(`\n${chalk.bold(`[${number}]`)} ${chalk.bold.red(item.name)} ${item.phone ? chalk.gray(`(${item.phone})`) : ''}`);
    log(`   ${chalk.red(`⚠️ 休眠状态: 超过${dormancyDays}天未联系`)}`);
    log(`   ${chalk.gray('📝 最后联系: ' + (item.latestFollowupDate ? format(item.latestFollowupDate, 'yyyy-MM-dd') : '无'))} (${daysSince})`);
    log(`   ${chalk.gray('📁 来源: ' + item.sources.join(', '))}`);
  });
  log('');
}

function printParseErrors(errors, log) {
  const encryptedErrors = errors.filter(e => e.isEncrypted);
  const otherErrors = errors.filter(e => !e.isEncrypted);
  
  if (encryptedErrors.length > 0) {
    log(chalk.bold.yellow(`\n⚠️ 加密/损坏文件（共${encryptedErrors.length}个）`));
    log(chalk.gray('='.repeat(80)));
    encryptedErrors.forEach((err, index) => {
      log(`\n${chalk.bold(`[${index + 1}]`)} ${chalk.red(err.file)}`);
      log(`   ${chalk.yellow('状态: ' + err.error)}`);
      log(`   ${chalk.gray('💡 建议: 请输入密码解锁文件，或使用 --exclude 参数跳过该文件')}`);
    });
  }
  
  if (otherErrors.length > 0) {
    log(chalk.bold.yellow(`\n⚠️ 解析失败文件（共${otherErrors.length}个）`));
    log(chalk.gray('='.repeat(80)));
    otherErrors.forEach((err, index) => {
      log(`\n${chalk.bold(`[${index + 1}]`)} ${chalk.red(err.file)}`);
      log(`   ${chalk.yellow('错误: ' + err.error)}`);
    });
  }
  log('');
}

function saveOutput(filePath, textLines, followupList, dormantList) {
  const ext = path.extname(filePath).toLowerCase();
  
  if (ext === '.json') {
    const jsonData = {
      generatedAt: new Date().toISOString(),
      followupList: followupList.map(item => ({
        name: item.name,
        phone: item.phone,
        latestFollowupDate: item.latestFollowupDate ? format(item.latestFollowupDate, 'yyyy-MM-dd') : null,
        nextContactDate: item.nextContactDate ? format(item.nextContactDate, 'yyyy-MM-dd') : null,
        urgency: item.urgency,
        reasons: item.reasons,
        isDormant: item.isDormant,
        overdueDays: item.overdueDays,
        todos: item.todos,
        sources: item.sources
      })),
      dormantList: dormantList.map(item => ({
        name: item.name,
        phone: item.phone,
        latestFollowupDate: item.latestFollowupDate ? format(item.latestFollowupDate, 'yyyy-MM-dd') : null,
        todos: item.todos,
        sources: item.sources
      }))
    };
    fs.writeFileSync(filePath, JSON.stringify(jsonData, null, 2), 'utf8');
  } else {
    const content = textLines.join('\n');
    fs.writeFileSync(filePath, content, 'utf8');
  }
}

function generateMockData(outputDir, config) {
  console.log(chalk.blue('\n📝 开始生成模拟数据...\n'));
  
  if (!fs.existsSync(outputDir)) {
    fs.mkdirSync(outputDir, { recursive: true });
  }
  
  const customerNames = [
    '张三科技有限公司', '李四进出口贸易', '王五智能制造', '赵六网络科技', 
    '钱七电子商务', '孙八软件开发', '周九数据服务', '吴十云计算',
    '郑十一人工智能', '王十二区块链', '冯十三物联网', '陈十四大数据',
    '褚十五金融科技', '卫十六医疗科技', '蒋十七教育科技', '沈十八文化传媒'
  ];
  
  const phonePrefixes = ['138', '139', '135', '136', '150', '151', '152', '186', '187', '188'];
  
  const todoTemplates = [
    '跟进合同签订进度', '确认报价细节', '安排产品演示', '讨论合作方案',
    '跟进付款进度', '发送产品资料', '预约上门拜访', '确认需求变更',
    '提供技术支持', '跟进售后服务', '确认参会时间', '讨论年度合作计划'
  ];
  
  const today = new Date();
  
  for (let fileNum = 1; fileNum <= config.fileCount; fileNum++) {
    const workbook = XLSX.utils.book_new();
    
    const mainSheetData = [
      ['客户名称', '电话', '跟进日期', '下次联系', '待办事项', '跟进内容']
    ];
    
    const historySheetData = [
      ['客户名', '联系方式', '联系日期', '沟通内容', '下次跟进日期', '备注']
    ];
    
    for (let i = 0; i < config.customersPerFile; i++) {
      const customerIndex = (fileNum - 1) * config.customersPerFile + i;
      const name = customerNames[customerIndex % customerNames.length];
      const phone = phonePrefixes[Math.floor(Math.random() * phonePrefixes.length)] + 
                   String(Math.floor(Math.random() * 100000000)).padStart(8, '0');
      
      const daysAgo = Math.floor(Math.random() * 60);
      const followupDate = addDays(today, -daysAgo);
      
      let nextContactDays = Math.floor(Math.random() * 14);
      if (Math.random() > 0.7) {
        nextContactDays = -Math.floor(Math.random() * 7);
      }
      const nextContactDate = addDays(today, nextContactDays);
      
      const todo = todoTemplates[Math.floor(Math.random() * todoTemplates.length)];
      
      mainSheetData.push([
        name,
        phone,
        format(followupDate, 'yyyy-MM-dd'),
        format(nextContactDate, 'yyyy-MM-dd'),
        todo,
        `与客户${name}进行了友好沟通，讨论了合作细节`
      ]);
      
      historySheetData.push([
        name,
        phone,
        format(addDays(followupDate, -Math.floor(Math.random() * 30)), 'yyyy-MM-dd'),
        `历史跟进记录 - ${name}`,
        format(addDays(nextContactDate, -Math.floor(Math.random() * 10)), 'yyyy-MM-dd'),
        '历史备注信息'
      ]);
    }
    
    const mainSheet = XLSX.utils.aoa_to_sheet(mainSheetData);
    XLSX.utils.book_append_sheet(workbook, mainSheet, '客户跟进记录表');
    
    const historySheet = XLSX.utils.aoa_to_sheet(historySheetData);
    XLSX.utils.book_append_sheet(workbook, historySheet, '历史联系记录');
    
    const filePath = path.join(outputDir, `客户联系记录_${fileNum}.xlsx`);
    XLSX.writeFile(workbook, filePath);
    
    console.log(chalk.green(`✅ 已生成: ${path.basename(filePath)}`));
    console.log(chalk.gray(`   - 工作表: 客户跟进记录表, 历史联系记录`));
    console.log(chalk.gray(`   - 客户数量: ${config.customersPerFile}\n`));
  }
  
  console.log(chalk.bold.blue('\n📊 模拟数据生成完成！'));
  console.log(chalk.gray(`输出目录: ${outputDir}`));
  console.log(chalk.gray(`生成文件: ${config.fileCount}个`));
  console.log(chalk.gray(`总客户数: ${config.fileCount * config.customersPerFile}\n`));
  
  console.log(chalk.yellow('💡 提示：运行以下命令扫描生成的数据：'));
  console.log(chalk.cyan(`   followup scan "${outputDir}"\n`));
}
