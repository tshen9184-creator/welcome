const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
        ShadingType, PageNumber, PageBreak, LevelFormat } = require('docx');
const fs = require('fs');

// 边框样式
const border = { style: BorderStyle.SINGLE, size: 1, color: "999999" };
const borders = { top: border, bottom: border, left: border, right: border };

// 创建标题段落
function createHeading(text, level) {
    return new Paragraph({
        heading: level,
        spacing: { before: 200, after: 100 },
        children: [new TextRun({ text, bold: true })]
    });
}

// 创建普通段落
function createPara(text, indent = false) {
    return new Paragraph({
        spacing: { after: 60 },
        indent: indent ? { firstLine: 480 } : {},
        children: [new TextRun({ text, size: 22 })]
    });
}

// 创建函数条目（函数名 + 功能说明）
function createFuncItem(funcName, description) {
    return new Paragraph({
        spacing: { after: 40 },
        children: [
            new TextRun({ text: funcName, bold: true, size: 21, font: "Consolas" }),
            new TextRun({ text: " — " + description, size: 21 })
        ]
    });
}

// 创建模块表格
function createModuleTable(moduleName, commonFuncs, otherFuncs) {
    const rows = [];
    
    // 表头行
    rows.push(new TableRow({
        children: [
            new TableCell({
                borders,
                width: { size: 2000, type: WidthType.DXA },
                shading: { fill: "2B579A", type: ShadingType.CLEAR },
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
                children: [new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: moduleName, bold: true, color: "FFFFFF", size: 22 })]
                })]
            }),
            new TableCell({
                borders,
                width: { size: 7000, type: WidthType.DXA },
                shading: { fill: "2B579A", type: ShadingType.CLEAR },
                margins: { top: 60, bottom: 60, left: 100, right: 100 },
                children: [new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [new TextRun({ text: "函数说明", bold: true, color: "FFFFFF", size: 22 })]
                })]
            })
        ]
    }));

    // 最常用函数标题行
    rows.push(new TableRow({
        children: [
            new TableCell({
                borders,
                width: { size: 2000, type: WidthType.DXA },
                shading: { fill: "E8F0FE", type: ShadingType.CLEAR },
                margins: { top: 50, bottom: 50, left: 100, right: 100 },
                children: [new Paragraph({
                    children: [new TextRun({ text: "最常用函数", bold: true, size: 21 })]
                })]
            }),
            new TableCell({
                borders,
                width: { size: 7000, type: WidthType.DXA },
                shading: { fill: "E8F0FE", type: ShadingType.CLEAR },
                margins: { top: 50, bottom: 50, left: 100, right: 100 },
                children: [new Paragraph({
                    children: [new TextRun({ text: "", size: 21 })]
                })]
            })
        ]
    }));

    // 最常用函数内容
    commonFuncs.forEach(([func, desc]) => {
        rows.push(new TableRow({
            children: [
                new TableCell({
                    borders,
                    width: { size: 2000, type: WidthType.DXA },
                    margins: { top: 40, bottom: 40, left: 100, right: 100 },
                    children: [new Paragraph({
                        children: [new TextRun({ text: func, font: "Consolas", size: 20 })]
                    })]
                }),
                new TableCell({
                    borders,
                    width: { size: 7000, type: WidthType.DXA },
                    margins: { top: 40, bottom: 40, left: 100, right: 100 },
                    children: [new Paragraph({
                        children: [new TextRun({ text: desc, size: 20 })]
                    })]
                })
            ]
        }));
    });

    // 其他函数标题行
    rows.push(new TableRow({
        children: [
            new TableCell({
                borders,
                width: { size: 2000, type: WidthType.DXA },
                shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
                margins: { top: 50, bottom: 50, left: 100, right: 100 },
                children: [new Paragraph({
                    children: [new TextRun({ text: "其他函数", bold: true, size: 21 })]
                })]
            }),
            new TableCell({
                borders,
                width: { size: 7000, type: WidthType.DXA },
                shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
                margins: { top: 50, bottom: 50, left: 100, right: 100 },
                children: [new Paragraph({
                    children: [new TextRun({ text: "", size: 21 })]
                })]
            })
        ]
    }));

    // 其他函数内容
    otherFuncs.forEach(([func, desc]) => {
        rows.push(new TableRow({
            children: [
                new TableCell({
                    borders,
                    width: { size: 2000, type: WidthType.DXA },
                    margins: { top: 40, bottom: 40, left: 100, right: 100 },
                    children: [new Paragraph({
                        children: [new TextRun({ text: func, font: "Consolas", size: 20 })]
                    })]
                }),
                new TableCell({
                    borders,
                    width: { size: 7000, type: WidthType.DXA },
                    margins: { top: 40, bottom: 40, left: 100, right: 100 },
                    children: [new Paragraph({
                        children: [new TextRun({ text: desc, size: 20 })]
                    })]
                })
            ]
        }));
    });

    return new Table({
        width: { size: 9000, type: WidthType.DXA },
        columnWidths: [2000, 7000],
        rows
    });
}

// 文档内容
const children = [];

// ===== 封面 =====
children.push(new Paragraph({ spacing: { before: 3000 }, children: [] }));
children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 200 },
    children: [new TextRun({ text: "MSPM0G3519 单片机", size: 48, bold: true, color: "2B579A" })]
}));
children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 600 },
    children: [new TextRun({ text: "库函数速查手册", size: 40, bold: true, color: "2B579A" })]
}));
children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 200 },
    children: [new TextRun({ text: "TI DriverLib + 用户BSP 全模块整理", size: 24, color: "666666" })]
}));
children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 2000 },
    children: [new TextRun({ text: "Welcome 项目", size: 20, color: "888888" })]
}));
children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "2026年8月", size: 20, color: "888888" })]
}));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ===== 目录页 =====
children.push(createHeading("目录", HeadingLevel.HEADING_1));
children.push(createPara("一、项目功能概述"));
children.push(createPara("二、TI DriverLib 官方库函数"));
children.push(createPara("    1. GPIO 模块"));
children.push(createPara("    2. UART 模块"));
children.push(createPara("    3. ADC12 模块"));
children.push(createPara("    4. SPI 模块"));
children.push(createPara("    5. I2C 模块"));
children.push(createPara("    6. TimerG 通用定时器模块"));
children.push(createPara("    7. TimerA 高级定时器模块"));
children.push(createPara("    8. DAC12 数模转换模块"));
children.push(createPara("    9. SysTick 系统滴答模块"));
children.push(createPara("    10. Core 系统核心模块"));
children.push(createPara("三、用户自定义 BSP 函数"));
children.push(createPara("    1. LED 模块"));
children.push(createPara("    2. KEY 按键模块"));
children.push(createPara("    3. KeyBoard 矩阵键盘模块"));
children.push(createPara("    4. UART0 串口模块"));
children.push(createPara("    5. ADC0 模数转换模块"));
children.push(createPara("    6. SPI0_OLED 显示屏模块"));
children.push(createPara("    7. SPI1 总线模块"));
children.push(createPara("    8. TimerA1 定时模块"));
children.push(createPara("    9. TimerG0 LED蜂鸣器模块"));
children.push(createPara("    10. TimerG6 PWM_RGB 模块"));
children.push(createPara("    11. W25Q64 Flash模块"));
children.push(createPara("    12. MYI2C1 软件I2C模块"));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ===== 第一部分：项目功能概述 =====
children.push(createHeading("一、项目功能概述", HeadingLevel.HEADING_1));
children.push(createPara("本项目基于 TI MSPM0G3519 微控制器开发，是一个综合性的单片机学习与验证平台，核心功能为按键控制播放欢迎音频（8kHz采样率PCM音频通过DAC12输出）。", true));
children.push(createPara("项目集成了丰富的板级支持包（BSP），覆盖GPIO、UART、ADC、SPI、I2C、定时器、PWM、DAC、OLED显示、Flash存储、IMU陀螺仪、矩阵键盘等常用外设，为后续功能扩展提供了完整的驱动基础。", true));
children.push(createPara("芯片主频：80MHz（BUSCLK）", true));
children.push(createPara("开发环境：Keil uVision + TI SysConfig", true));
children.push(createPara("驱动库：TI DriverLib（dl_前缀）", true));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ===== 第二部分：TI DriverLib 官方库函数 =====
children.push(createHeading("二、TI DriverLib 官方库函数", HeadingLevel.HEADING_1));
children.push(createPara("TI DriverLib 是 MSPM0 系列的官方驱动库，函数均以 DL_ 前缀开头，提供直接操作寄存器的封装。以下按模块整理最常用函数。", true));

// 1. GPIO模块
children.push(createHeading("1. GPIO 模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("GPIO",
    [
        ["DL_GPIO_setPins", "设置指定GPIO引脚为高电平（输出模式）"],
        ["DL_GPIO_clearPins", "清除指定GPIO引脚为低电平（输出模式）"],
        ["DL_GPIO_togglePins", "翻转指定GPIO引脚电平"],
        ["DL_GPIO_readPins", "读取指定GPIO引脚的输入电平状态"],
        ["DL_GPIO_writePins", "同时写入多个GPIO引脚的电平值"],
        ["DL_GPIO_initDigitalOutput", "初始化引脚为数字输出模式"],
        ["DL_GPIO_initDigitalInput", "初始化引脚为数字输入模式"],
        ["DL_GPIO_enableInterrupt", "使能指定GPIO引脚的中断"],
        ["DL_GPIO_clearInterruptStatus", "清除GPIO中断标志位"],
    ],
    [
        ["DL_GPIO_enablePower", "使能GPIO模块电源"],
        ["DL_GPIO_disablePower", "禁用GPIO模块电源"],
        ["DL_GPIO_reset", "复位GPIO模块"],
        ["DL_GPIO_initPeripheralFunction", "初始化引脚为外设功能模式"],
        ["DL_GPIO_enableOutput", "使能GPIO输出"],
        ["DL_GPIO_disableOutput", "禁用GPIO输出"],
        ["DL_GPIO_enableWakeUp", "使能引脚唤醒功能"],
        ["DL_GPIO_disableWakeUp", "禁用引脚唤醒功能"],
        ["DL_GPIO_getPendingInterrupt", "获取当前挂起的GPIO中断"],
        ["DL_GPIO_setDigitalInternalResistor", "设置数字引脚内部上下拉电阻"],
        ["DL_GPIO_enableDMAAccess", "使能GPIO DMA访问"],
        ["DL_GPIO_disableDMAAccess", "禁用GPIO DMA访问"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 2. UART模块
children.push(createHeading("2. UART 模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("UART",
    [
        ["DL_UART_Main_transmitData", "发送一个字节数据（非阻塞）"],
        ["DL_UART_receiveData", "接收一个字节数据（非阻塞）"],
        ["DL_UART_receiveDataBlocking", "阻塞方式接收一个字节"],
        ["DL_UART_fillTXFIFO", "填充发送FIFO，返回实际写入字节数"],
        ["DL_UART_isBusy", "检查UART是否正在传输数据"],
        ["DL_UART_configBaudRate", "配置UART波特率"],
        ["DL_UART_init", "初始化UART模块"],
        ["DL_UART_enable", "使能UART模块"],
        ["DL_UART_enableInterrupt", "使能UART中断"],
    ],
    [
        ["DL_UART_enablePower", "使能UART电源"],
        ["DL_UART_disablePower", "禁用UART电源"],
        ["DL_UART_reset", "复位UART模块"],
        ["DL_UART_disable", "禁用UART模块"],
        ["DL_UART_setClockConfig", "设置UART时钟配置"],
        ["DL_UART_getClockConfig", "获取UART时钟配置"],
        ["DL_UART_setParityMode", "设置校验位模式（无/奇/偶）"],
        ["DL_UART_setStopBits", "设置停止位数量"],
        ["DL_UART_setWordLength", "设置数据位长度"],
        ["DL_UART_enableFIFOs", "使能收发FIFO"],
        ["DL_UART_disableFIFOs", "禁用收发FIFO"],
        ["DL_UART_setDirection", "设置UART收发方向"],
        ["DL_UART_enableLoopbackMode", "使能回环模式（自测用）"],
        ["DL_UART_getPendingInterrupt", "获取挂起的UART中断"],
        ["DL_UART_clearInterruptStatus", "清除UART中断标志"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 3. ADC12模块
children.push(createHeading("3. ADC12 模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("ADC12",
    [
        ["DL_ADC12_startConversion", "启动ADC转换"],
        ["DL_ADC12_stopConversion", "停止ADC转换"],
        ["DL_ADC12_getMemResult", "读取指定存储器的转换结果"],
        ["DL_ADC12_configConversionMem", "配置ADC转换存储器通道"],
        ["DL_ADC12_initSingleSample", "初始化为单次采样模式"],
        ["DL_ADC12_initSeqSample", "初始化为序列采样模式"],
        ["DL_ADC12_enableConversions", "使能ADC转换功能"],
        ["DL_ADC12_getStatus", "获取ADC状态寄存器"],
        ["DL_ADC12_enableInterrupt", "使能ADC中断"],
    ],
    [
        ["DL_ADC12_enablePower", "使能ADC电源"],
        ["DL_ADC12_disablePower", "禁用ADC电源"],
        ["DL_ADC12_reset", "复位ADC模块"],
        ["DL_ADC12_setClockConfig", "设置ADC时钟配置"],
        ["DL_ADC12_setSampleTime0", "设置采样时间0"],
        ["DL_ADC12_setSampleTime1", "设置采样时间1"],
        ["DL_ADC12_configHwAverage", "配置硬件平均功能"],
        ["DL_ADC12_enableDMA", "使能ADC DMA传输"],
        ["DL_ADC12_disableDMA", "禁用ADC DMA传输"],
        ["DL_ADC12_enableFIFO", "使能ADC FIFO"],
        ["DL_ADC12_getFIFOData", "读取FIFO数据"],
        ["DL_ADC12_setPowerDownMode", "设置掉电模式"],
        ["DL_ADC12_configWinCompLowThld", "配置窗口比较低阈值"],
        ["DL_ADC12_configWinCompHighThld", "配置窗口比较高阈值"],
        ["DL_ADC12_getPendingInterrupt", "获取挂起的ADC中断"],
        ["DL_ADC12_clearInterruptStatus", "清除ADC中断标志"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 4. SPI模块
children.push(createHeading("4. SPI 模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("SPI",
    [
        ["DL_SPI_transmitData8", "发送8位数据（非阻塞）"],
        ["DL_SPI_receiveData8", "接收8位数据（非阻塞）"],
        ["DL_SPI_transmitDataBlocking8", "阻塞方式发送8位数据"],
        ["DL_SPI_receiveDataBlocking8", "阻塞方式接收8位数据"],
        ["DL_SPI_isTXFIFOEmpty", "检查发送FIFO是否为空"],
        ["DL_SPI_isRXFIFOEmpty", "检查接收FIFO是否为空"],
        ["DL_SPI_isBusy", "检查SPI是否正在传输"],
        ["DL_SPI_init", "初始化SPI模块"],
        ["DL_SPI_setMode", "设置SPI模式（0/1/2/3）"],
    ],
    [
        ["DL_SPI_enablePower", "使能SPI电源"],
        ["DL_SPI_disablePower", "禁用SPI电源"],
        ["DL_SPI_reset", "复位SPI模块"],
        ["DL_SPI_enable", "使能SPI模块"],
        ["DL_SPI_disable", "禁用SPI模块"],
        ["DL_SPI_setClockConfig", "设置SPI时钟配置"],
        ["DL_SPI_setDataSize", "设置数据帧大小"],
        ["DL_SPI_setBitOrder", "设置位顺序（MSB/LSB优先）"],
        ["DL_SPI_setFrameFormat", "设置帧格式"],
        ["DL_SPI_setParity", "设置校验模式"],
        ["DL_SPI_enableLoopbackMode", "使能回环模式"],
        ["DL_SPI_setChipSelect", "设置片选信号"],
        ["DL_SPI_enablePacking", "使能数据打包模式"],
        ["DL_SPI_setFIFOThreshold", "设置FIFO阈值"],
        ["DL_SPI_enableInterrupt", "使能SPI中断"],
    ]
));

children.push(new Paragraph({ children: [new PageBreak()] }));

// 5. I2C模块
children.push(createHeading("5. I2C 模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("I2C",
    [
        ["DL_I2C_startControllerTransfer", "启动主机传输（发送/接收）"],
        ["DL_I2C_fillControllerTXFIFO", "填充主机发送FIFO"],
        ["DL_I2C_flushControllerTXFIFO", "清空主机发送FIFO"],
        ["DL_I2C_flushControllerRXFIFO", "清空主机接收FIFO"],
        ["DL_I2C_isControllerTXFIFOFull", "检查主机发送FIFO是否满"],
        ["DL_I2C_isControllerTXFIFOEmpty", "检查主机发送FIFO是否空"],
        ["DL_I2C_isControllerRXFIFOEmpty", "检查主机接收FIFO是否空"],
        ["DL_I2C_setTargetAddress", "设置从机地址"],
        ["DL_I2C_resetControllerTransfer", "复位主机传输状态"],
    ],
    [
        ["DL_I2C_enablePower", "使能I2C电源"],
        ["DL_I2C_disablePower", "禁用I2C电源"],
        ["DL_I2C_reset", "复位I2C模块"],
        ["DL_I2C_setClockConfig", "设置I2C时钟配置"],
        ["DL_I2C_selectClockSource", "选择时钟源"],
        ["DL_I2C_selectClockDivider", "选择时钟分频系数"],
        ["DL_I2C_setControllerDirection", "设置主机传输方向"],
        ["DL_I2C_setControllerAddressingMode", "设置地址模式（7位/10位）"],
        ["DL_I2C_enableControllerACKOverride", "使能ACK覆盖"],
        ["DL_I2C_enableControllerPEC", "使能PEC校验"],
        ["DL_I2C_setAnalogGlitchFilterPulseWidth", "设置模拟毛刺滤波器脉宽"],
        ["DL_I2C_setDigitalGlitchFilterPulseWidth", "设置数字毛刺滤波器脉宽"],
        ["DL_I2C_enableInterrupt", "使能I2C中断"],
        ["DL_I2C_getPendingInterrupt", "获取挂起的I2C中断"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 6. TimerG模块
children.push(createHeading("6. TimerG 通用定时器模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("TimerG",
    [
        ["DL_TimerG_startCounter", "启动定时器计数器"],
        ["DL_TimerG_stopCounter", "停止定时器计数器"],
        ["DL_TimerG_getPendingInterrupt", "获取挂起的定时器中断"],
        ["DL_TimerG_setPeriod", "设置定时器周期值"],
        ["DL_TimerG_setCompareValue", "设置比较值（PWM占空比）"],
        ["DL_TimerG_initPWMMode", "初始化为PWM模式"],
        ["DL_TimerG_initOneShotMode", "初始化为单次触发模式"],
        ["DL_TimerG_enableInterrupt", "使能定时器中断"],
        ["DL_TimerG_clearInterruptStatus", "清除定时器中断标志"],
    ],
    [
        ["DL_TimerG_enablePower", "使能TimerG电源"],
        ["DL_TimerG_disablePower", "禁用TimerG电源"],
        ["DL_TimerG_reset", "复位TimerG模块"],
        ["DL_TimerG_enable", "使能TimerG模块"],
        ["DL_TimerG_disable", "禁用TimerG模块"],
        ["DL_TimerG_setClockConfig", "设置时钟配置"],
        ["DL_TimerG_getClockConfig", "获取时钟配置"],
        ["DL_TimerG_setCounter", "设置计数器当前值"],
        ["DL_TimerG_getCounter", "读取计数器当前值"],
        ["DL_TimerG_configCapture", "配置输入捕获功能"],
        ["DL_TimerG_enableDMA", "使能DMA触发"],
        ["DL_TimerG_disableDMA", "禁用DMA触发"],
        ["DL_TimerG_setPolarity", "设置输出极性"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 7. TimerA模块
children.push(createHeading("7. TimerA 高级定时器模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("TimerA",
    [
        ["DL_TimerA_startCounter", "启动定时器计数器"],
        ["DL_TimerA_stopCounter", "停止定时器计数器"],
        ["DL_TimerA_setPeriod", "设置定时器周期值"],
        ["DL_TimerA_setCompareValue", "设置比较捕获值"],
        ["DL_TimerA_initPWMMode", "初始化为PWM模式"],
        ["DL_TimerA_getPendingInterrupt", "获取挂起的中断"],
        ["DL_TimerA_enableInterrupt", "使能定时器中断"],
        ["DL_TimerA_clearInterruptStatus", "清除中断标志"],
    ],
    [
        ["DL_TimerA_enablePower", "使能TimerA电源"],
        ["DL_TimerA_disablePower", "禁用TimerA电源"],
        ["DL_TimerA_reset", "复位TimerA模块"],
        ["DL_TimerA_setClockConfig", "设置时钟配置"],
        ["DL_TimerA_getCounter", "读取计数器值"],
        ["DL_TimerA_setCounter", "设置计数器值"],
        ["DL_TimerA_configDeadBand", "配置死区时间"],
        ["DL_TimerA_enableDMA", "使能DMA触发"],
        ["DL_TimerA_saveConfiguration", "保存定时器配置"],
        ["DL_TimerA_restoreConfiguration", "恢复定时器配置"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 8. DAC12模块
children.push(createHeading("8. DAC12 数模转换模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("DAC12",
    [
        ["DL_DAC12_output12", "输出12位DAC数据值"],
        ["DL_DAC12_output8", "输出8位DAC数据值"],
        ["DL_DAC12_init", "初始化DAC模块"],
        ["DL_DAC12_enable", "使能DAC模块"],
        ["DL_DAC12_disable", "禁用DAC模块"],
        ["DL_DAC12_enableOutputPin", "使能DAC输出引脚"],
        ["DL_DAC12_setReferenceVoltageSource", "设置参考电压源"],
        ["DL_DAC12_fillFIFO12", "填充12位FIFO"],
    ],
    [
        ["DL_DAC12_enablePower", "使能DAC电源"],
        ["DL_DAC12_disablePower", "禁用DAC电源"],
        ["DL_DAC12_reset", "复位DAC模块"],
        ["DL_DAC12_configDataFormat", "配置数据格式"],
        ["DL_DAC12_setAmplifier", "设置放大器配置"],
        ["DL_DAC12_getAmplifier", "获取放大器配置"],
        ["DL_DAC12_enableFIFO", "使能FIFO模式"],
        ["DL_DAC12_disableFIFO", "禁用FIFO模式"],
        ["DL_DAC12_setFIFOThreshold", "设置FIFO阈值"],
        ["DL_DAC12_enableDMATrigger", "使能DMA触发"],
        ["DL_DAC12_disableDMATrigger", "禁用DMA触发"],
        ["DL_DAC12_enableSampleTimeGenerator", "使能采样时间发生器"],
        ["DL_DAC12_setSampleRate", "设置采样率"],
        ["DL_DAC12_startCalibration", "启动校准"],
        ["DL_DAC12_performSelfCalibrationBlocking", "执行自校准（阻塞）"],
    ]
));

children.push(new Paragraph({ children: [new PageBreak()] }));

// 9. SysTick模块
children.push(createHeading("9. SysTick 系统滴答模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("SysTick",
    [
        ["DL_SYSTICK_init", "初始化SysTick定时器"],
        ["DL_SYSTICK_setPeriod", "设置SysTick周期值"],
        ["DL_SYSTICK_getValue", "读取当前计数值"],
        ["DL_SYSTICK_resetValue", "复位计数值"],
        ["DL_SYSTICK_enableInterrupt", "使能SysTick中断"],
        ["DL_SYSTICK_disableInterrupt", "禁用SysTick中断"],
        ["DL_SYSTICK_enable", "使能SysTick计数器"],
        ["DL_SYSTICK_disable", "禁用SysTick计数器"],
    ],
    [
        ["DL_SYSTICK_config", "配置SysTick（宏封装）"],
        ["DL_SYSTICK_getPeriod", "获取周期值"],
        ["DL_SYSTICK_isEnabled", "检查是否已使能"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 10. Core核心模块
children.push(createHeading("10. Core 系统核心模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("Core / Common",
    [
        ["delay_cycles", "延时指定CPU周期数（最常用延时函数）"],
        ["DL_Common_delayCycles", "delay_cycles的底层实现"],
        ["DL_CORE_configInstruction", "配置指令缓存和预取"],
        ["SYSCFG_DL_init", "SysConfig生成的全局初始化函数"],
        ["NVIC_EnableIRQ", "使能指定中断（CMSIS标准）"],
        ["NVIC_DisableIRQ", "禁用指定中断（CMSIS标准）"],
    ],
    [
        ["DL_CORE_getImplementer", "获取内核实现者ID"],
        ["DL_CORE_getVariant", "获取内核变体版本"],
        ["DL_CORE_getArchitecture", "获取内核架构版本"],
        ["DL_CORE_getPartNumber", "获取内核部件号"],
        ["DL_CORE_getRevision", "获取内核修订版本"],
        ["DL_CORE_getInstructionConfig", "获取指令缓存配置"],
    ]
));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ===== 第三部分：用户自定义BSP函数 =====
children.push(createHeading("三、用户自定义 BSP 函数", HeadingLevel.HEADING_1));
children.push(createPara("以下为项目中用户自行封装的板级支持包（BSP）函数，基于 TI DriverLib 二次封装，提供更简洁的调用接口。", true));

// 1. LED模块
children.push(createHeading("1. LED 模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("LED",
    [
        ["LED_init", "初始化LED相关GPIO引脚"],
        ["LED1(en)", "宏：控制LED1亮灭，en=1亮，en=0灭"],
        ["LED2(en)", "宏：控制LED2亮灭，en=1亮，en=0灭"],
        ["LED1_toggle", "宏：翻转LED1电平状态"],
        ["LED2_toggle", "宏：翻转LED2电平状态"],
    ],
    [
        ["LED_L1_PORT", "宏：LED1所在GPIO端口"],
        ["LED_L1_PIN", "宏：LED1引脚号"],
        ["LED_L2_PORT", "宏：LED2所在GPIO端口"],
        ["LED_L2_PIN", "宏：LED2引脚号"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 2. KEY模块
children.push(createHeading("2. KEY 按键模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("KEY",
    [
        ["key_init", "初始化按键GPIO及中断"],
        ["KEY", "宏：读取按键引脚电平状态"],
        ["key_flag", "全局变量：按键中断标志位"],
    ],
    [
        ["KEY_PORT", "宏：按键所在GPIO端口"],
        ["KEY_B23_PIN", "宏：按键引脚号（PB23）"],
        ["KEY_INT_IRQN", "宏：按键中断号"],
        ["KEY_B23_IIDX", "宏：按键中断索引"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 3. KeyBoard模块
children.push(createHeading("3. KeyBoard 矩阵键盘模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("KeyBoard",
    [
        ["keyboard_init", "初始化4x4矩阵键盘GPIO"],
        ["get_keyboard_value", "扫描键盘并返回按下的键值（字符）"],
    ],
    [
        ["KEY_H1~H4_PORT", "宏：行线H1~H4所在GPIO端口"],
        ["KEY_H1~H4_PIN", "宏：行线H1~H4引脚号"],
        ["KEY_V1~V4_PORT", "宏：列线V1~V4所在GPIO端口"],
        ["KEY_V1~V4_PIN", "宏：列线V1~V4引脚号"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 4. UART0模块
children.push(createHeading("4. UART0 串口模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("UART0",
    [
        ["uart0_init", "初始化UART0，配置波特率"],
        ["delay_ms", "毫秒级延时函数（基于CPU周期）"],
        ["delay_us", "微秒级延时函数（基于CPU周期）"],
        ["doubleToStr", "浮点数转字符串函数"],
        ["printf", "标准库printf（已重定向到UART0）"],
    ],
    [
        ["fputc", "重定向：printf单字符输出底层"],
        ["fputs", "重定向：printf字符串输出底层"],
        ["UART0_INST", "宏：UART0外设实例"],
        ["UART_0_BAUD_RATE", "宏：默认波特率9600"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 5. ADC0模块
children.push(createHeading("5. ADC0 模数转换模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("ADC0",
    [
        ["adc0_init", "初始化ADC0及中断"],
        ["get_adc0_num_val", "获取6通道ADC采样值（存入数组）"],
        ["gCheckADC", "全局变量：ADC转换完成标志"],
    ],
    [
        ["ADC0_INST", "宏：ADC0外设实例"],
        ["ADC0_ADCMEM_0~5", "宏：ADC存储器0~5索引"],
        ["ADC0_ADCMEM_0_REF", "宏：参考电压（VDDA）"],
        ["ADC0_ADCMEM_0_REF_VOLTAGE_V", "宏：参考电压值3.3V"],
        ["GPIO_ADC0_C0~C5_PORT", "宏：ADC通道0~5端口"],
        ["GPIO_ADC0_C0~C5_PIN", "宏：ADC通道0~5引脚"],
    ]
));

children.push(new Paragraph({ children: [new PageBreak()] }));

// 6. SPI0_OLED模块
children.push(createHeading("6. SPI0_OLED 显示屏模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("SPI0_OLED",
    [
        ["OLED_Init", "OLED初始化（含SPI配置）"],
        ["OLED_Clear", "清屏函数"],
        ["OLED_ShowChar", "在指定位置显示单个字符"],
        ["OLED_ShowString", "在指定位置显示字符串"],
        ["OLED_ShowNum", "在指定位置显示数字"],
        ["OLED_ShowCHinese", "在指定位置显示汉字"],
        ["OLED_DrawPoint", "画点函数"],
        ["OLED_Display_On", "开启OLED显示"],
        ["OLED_Display_Off", "关闭OLED显示"],
    ],
    [
        ["OLED_spi0_init", "SPI0 OLED底层初始化"],
        ["OLED_WR_Byte", "向OLED写入一个字节（命令/数据）"],
        ["OLED_Set_Pos", "设置光标位置"],
        ["OLED_Fill", "填充指定区域"],
        ["OLED_DrawBMP", "显示BMP位图"],
        ["OLED_CS_Clr/Set", "宏：片选引脚控制"],
        ["OLED_RST_Clr/Set", "宏：复位引脚控制"],
        ["OLED_DC_Clr/Set", "宏：数据/命令选择控制"],
        ["X_WIDTH / Y_WIDTH", "宏：OLED分辨率128x64"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 7. SPI1模块
children.push(createHeading("7. SPI1 总线模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("SPI1",
    [
        ["spi1_read_write_byte", "SPI1读写一个字节（同时收发）"],
        ["SPI1_CS_IMU(x)", "宏：IMU设备片选控制"],
    ],
    [
        ["IMU_PORT", "宏：IMU片选所在端口"],
        ["IMU_CS_IMU_PIN", "宏：IMU片选引脚号"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 8. TimerA1模块
children.push(createHeading("8. TimerA1 定时模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("TimerA1",
    [
        ["TimerA1_init", "初始化TimerA1定时器（100us中断）"],
        ["nowtime", "全局变量：当前时间计数（100us单位）"],
    ],
    [
        ["TimerA1_IRQHandler", "TimerA1中断服务函数"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 9. TimerG0模块
children.push(createHeading("9. TimerG0 LED蜂鸣器模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("TimerG0_LED_BUZZER",
    [
        ["timg0_led_buzzer_init", "初始化TimerG0，用于LED和蜂鸣器PWM"],
        ["set_led_buzzer", "设置频率、LED占空比、蜂鸣器占空比"],
    ],
    [
        ["TIMG0_INST", "宏：TimerG0外设实例"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 10. TimerG6模块
children.push(createHeading("10. TimerG6 PWM_RGB 模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("TimerG6_PWM_RGB",
    [
        ["timerg6_pwm_rgb_init", "初始化TimerG6 PWM，用于RGB灯"],
        ["set_RGB", "设置RGB三色亮度（0-255）"],
        ["set_RGB_TRNG", "设置随机颜色（基于真随机数）"],
        ["TRNG_init", "初始化真随机数发生器"],
        ["get_TRNG", "获取32位真随机数"],
    ],
    [
        ["RGB_PWM_INST", "宏：RGB PWM定时器实例（TIMA1）"],
        ["RGB_PWM_INST_CLK_FREQ", "宏：定时器时钟80MHz"],
        ["GPIO_RGB_PWM_C0_PORT/PIN", "宏：RGB PWM通道0引脚"],
        ["GPIO_RGB_PWM_C0_IDX", "宏：PWM通道索引"],
    ]
));

children.push(new Paragraph({ children: [new PageBreak()] }));

// 11. W25Q64模块
children.push(createHeading("11. W25Q64 Flash 模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("W25Q64",
    [
        ["W25Q64_readID", "读取W25Q64芯片ID"],
        ["W25Q64_read", "从指定地址读取数据"],
        ["W25Q64_write", "向指定地址写入数据"],
        ["SPI1_CS_W25Q64(x)", "宏：W25Q64片选控制"],
    ],
    [
        ["W25Q64_PORT", "宏：W25Q64片选端口"],
        ["W25Q64_CS_W25Q64_PIN", "宏：W25Q64片选引脚"],
    ]
));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));

// 12. MYI2C1模块
children.push(createHeading("12. MYI2C1 软件I2C模块", HeadingLevel.HEADING_2));
children.push(createModuleTable("MYI2C1",
    [
        ["MyI2C_Init", "初始化软件I2C引脚"],
        ["MyI2C_Start", "产生I2C起始信号"],
        ["MyI2C_Stop", "产生I2C停止信号"],
        ["MyI2C_SendByte", "发送一个字节数据"],
        ["MyI2C_ReceiveByte", "接收一个字节数据"],
        ["MyI2C_SendAck", "发送应答/非应答位"],
        ["MyI2C_ReceiveAck", "接收从机应答"],
        ["AT24C02_WriteReg", "向AT24C02指定寄存器写数据"],
        ["AT24C02_ReadReg", "从AT24C02指定寄存器读数据"],
    ],
    [
        ["IIC_Start", "旧版：起始信号"],
        ["IIC_Stop", "旧版：停止信号"],
        ["IIC_Send_Byte", "旧版：发送字节"],
        ["IIC_Read_Byte", "旧版：接收字节"],
        ["IIC_Wait_Ack", "旧版：等待应答"],
        ["IIC_Ack", "旧版：发送应答"],
        ["IIC_NAck", "旧版：发送非应答"],
        ["READ_SDA", "宏：读取SDA引脚电平"],
        ["SDA_OUT / SCL_OUT", "宏：设置SDA/SCL为输出模式"],
        ["MyI2C_W_SCL", "设置SCL引脚电平"],
        ["MyI2C_W_SDA", "设置SDA引脚电平"],
        ["MyI2C_R_SDA", "读取SDA引脚电平"],
        ["Delay_us / Delay_ms", "软件延时函数"],
        ["sensirion_i2c_read", "Sensirion传感器I2C读取"],
        ["read_AT24C02_byte", "读取AT24C02单字节"],
    ]
));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ===== 第四部分：初学者概念入门 =====
children.push(createHeading("四、初学者概念入门", HeadingLevel.HEADING_1));
children.push(createPara("本章面向单片机初学者，用通俗易懂的语言解释项目中涉及的核心概念。不需要死记硬背，理解原理即可。", true));

// 1. GPIO
children.push(createHeading("1. GPIO — 通用输入输出口", HeadingLevel.HEADING_2));
children.push(createPara("GPIO 是 General Purpose Input/Output 的缩写，中文叫\"通用输入输出口\"。", true));
children.push(createPara("通俗理解：你可以把 GPIO 想象成单片机的\"手\"和\"眼睛\"。", true));
children.push(createPara("• 作为输出（Output）：就像\"手\"，可以控制外部设备的开关。比如让LED灯亮或灭，让继电器吸合或断开。你给它一个高电平（3.3V），它就输出3.3V；给低电平（0V），它就输出0V。", true));
children.push(createPara("• 作为输入（Input）：就像\"眼睛\"，可以感知外部信号。比如检测按键有没有被按下（按下时引脚变低电平），检测传感器有没有输出信号。", true));
children.push(createPara("项目中的例子：LED1(en) 就是控制GPIO输出高低电平来控制LED亮灭；KEY 就是读取GPIO输入电平来判断按键是否按下。", true));

children.push(new Paragraph({ spacing: { before: 150 }, children: [] }));

// 2. UART
children.push(createHeading("2. UART — 串口通信", HeadingLevel.HEADING_2));
children.push(createPara("UART 是 Universal Asynchronous Receiver/Transmitter 的缩写，中文叫\"通用异步收发传输器\"，俗称\"串口\"。", true));
children.push(createPara("通俗理解：UART 就像单片机的\"电话\"，用来和其他设备（比如电脑、蓝牙模块、GPS模块）一对一聊天。", true));
children.push(createPara("它只需要两根线就能通信：TX（发送）和 RX（接收）。注意：A的TX要接B的RX，A的RX要接B的TX，交叉连接。", true));
children.push(createPara("关键概念：", true));
children.push(createPara("• 波特率（Baud Rate）：通信速度，单位是bps（位每秒）。常见值有9600、115200。就像说话速度，双方必须一样才能听懂对方。9600就是每秒传9600个二进制位。", true));
children.push(createPara("• 异步：不需要额外的时钟线，双方各自用自己的时钟，靠约定的波特率来同步。就像两个人打电话，不需要额外打节拍，靠约定的语速交流。", true));
children.push(createPara("项目中的例子：uart0_init(9600) 就是初始化串口，波特率设为9600；printf() 函数底层就是通过UART把字符发到电脑上显示。", true));

children.push(new Paragraph({ spacing: { before: 150 }, children: [] }));

// 3. ADC
children.push(createHeading("3. ADC — 模数转换", HeadingLevel.HEADING_2));
children.push(createPara("ADC 是 Analog-to-Digital Converter 的缩写，中文叫\"模数转换器\"。", true));
children.push(createPara("通俗理解：ADC 就像一把\"电子尺子\"，用来测量电压的具体数值。", true));
children.push(createPara("现实世界的信号都是\"模拟\"的——比如温度传感器输出的电压是连续变化的，可能是1.23V、2.456V。但单片机只能处理数字信号（0和1）。ADC的作用就是把连续的模拟电压转换成离散的数字值。", true));
children.push(createPara("关键概念：", true));
children.push(createPara("• 分辨率（Resolution）：比如12位ADC，就是把参考电压分成2^12=4096份。如果参考电压是3.3V，那么每份就是 3.3V/4096 ≈ 0.0008V = 0.8mV。也就是说，它能测出0.8mV的电压变化。位数越高，测量越精确。", true));
children.push(createPara("• 参考电压（Reference Voltage）：测量的\"标尺\"。比如参考电压是3.3V，那么ADC能测量的范围就是0~3.3V。如果输入电压超过3.3V，就测不准了（甚至可能烧坏芯片）。", true));
children.push(createPara("• 通道（Channel）：一个ADC模块可以有多个输入通道，就像一把尺子可以量多个东西，但一次只能量一个（或者按顺序轮流量，叫\"序列采样\"）。", true));
children.push(createPara("项目中的例子：get_adc0_num_val() 就是读取6个通道的ADC采样值，返回的是0~4095之间的数字，换算成电压就是 值 * 3.3 / 4096 伏。", true));

children.push(new Paragraph({ spacing: { before: 150 }, children: [] }));

// 4. DAC
children.push(createHeading("4. DAC — 数模转换", HeadingLevel.HEADING_2));
children.push(createPara("DAC 是 Digital-to-Analog Converter 的缩写，中文叫\"数模转换器\"。", true));
children.push(createPara("通俗理解：DAC 和 ADC 正好相反。ADC是\"把电压变成数字\"，DAC是\"把数字变成电压\"。", true));
children.push(createPara("你给DAC一个数字值（比如2048），它就输出对应的模拟电压。如果是12位DAC、参考电压3.3V，那么2048对应的就是 2048 * 3.3 / 4096 = 1.65V。", true));
children.push(createPara("常见用途：", true));
children.push(createPara("• 生成音频信号：给DAC送入不同的数值，就能输出不同的电压，连起来就是声音波形。本项目的欢迎音乐就是这么播放的。", true));
children.push(createPara("• 产生可调电压：比如用来控制LED的亮度、电机的速度等。", true));
children.push(createPara("项目中的例子：DL_DAC12_output12(DAC0, 2048) 就是让DAC输出1.65V的电压（中间值，作为音频的直流偏置）。", true));

children.push(new Paragraph({ children: [new PageBreak()] }));

// 5. SPI
children.push(createHeading("5. SPI — 串行外设接口", HeadingLevel.HEADING_2));
children.push(createPara("SPI 是 Serial Peripheral Interface 的缩写，中文叫\"串行外设接口\"。", true));
children.push(createPara("通俗理解：SPI 就像一个\"高速同步聊天协议\"，单片机是\"主人\"（主机），外面的芯片是\"客人\"（从机）。主人控制时钟节拍，客人跟着节拍说话。", true));
children.push(createPara("SPI 需要4根线：", true));
children.push(createPara("• SCK（Serial Clock）：时钟线，由主机产生，就像打节拍，告诉大家什么时候传数据。", true));
children.push(createPara("• MOSI（Master Out, Slave In）：主机输出、从机输入。数据从主机流向从机。", true));
children.push(createPara("• MISO（Master In, Slave Out）：主机输入、从机输出。数据从从机流向主机。", true));
children.push(createPara("• CS/SS（Chip Select / Slave Select）：片选线。主机可以接多个从机，通过拉低某根CS线来\"选中\"对应的从机，只有被选中的从机才会响应。就像点名：\"3号，你来说话\"。", true));
children.push(createPara("特点：", true));
children.push(createPara("• 速度快：可以达到几十MHz，比UART和I2C都快。", true));
children.push(createPara("• 全双工：发送和接收可以同时进行（MOSI和MISO各走各的）。", true));
children.push(createPara("• 没有应答机制：主机发出去就发出去了，不管从机有没有收到。", true));
children.push(createPara("项目中的例子：OLED显示屏、W25Q64 Flash芯片、IMU陀螺仪，都是通过SPI连接的。spi1_read_write_byte() 函数就是SPI收发一个字节的基本操作。", true));

children.push(new Paragraph({ spacing: { before: 150 }, children: [] }));

// 6. I2C
children.push(createHeading("6. I2C — 集成电路总线", HeadingLevel.HEADING_2));
children.push(createPara("I2C（读作\"I方C\"或\"I二C\"）是 Inter-Integrated Circuit 的缩写，中文叫\"集成电路总线\"。", true));
children.push(createPara("通俗理解：I2C 就像一条\"共享的聊天总线\"，很多设备都挂在这两根线上，靠\"地址\"来区分和谁说话。", true));
children.push(createPara("I2C 只需要两根线：", true));
children.push(createPara("• SCL（Serial Clock）：时钟线，由主机产生节拍。", true));
children.push(createPara("• SDA（Serial Data）：数据线，数据在这根线上传输。", true));
children.push(createPara("关键特点：", true));
children.push(createPara("• 只需要两根线就能挂很多设备（理论上最多127个），节省引脚。每个设备有自己的地址（比如0x50、0x68），主机先发地址，对应地址的设备才会回应。", true));
children.push(createPara("• 半双工：同一时间只能一个方向传数据，不能同时收发。", true));
children.push(createPara("• 有应答机制：每发一个字节，接收方都要回复一个ACK（应答）信号，表示\"我收到了\"。", true));
children.push(createPara("• 速度比SPI慢：标准模式100kHz，快速模式400kHz，高速模式3.4MHz。", true));
children.push(createPara("软件I2C vs 硬件I2C：", true));
children.push(createPara("• 硬件I2C：单片机内部有专门的I2C外设，自动处理时序，CPU只需要读写寄存器就行，效率高。", true));
children.push(createPara("• 软件I2C：用普通GPIO引脚模拟I2C时序，自己控制SCL和SDA的高低电平来模拟协议。优点是引脚可以随便选、灵活；缺点是占用CPU时间、速度慢。本项目的 MYI2C1 就是软件I2C。", true));
children.push(createPara("项目中的例子：AT24C02（EEPROM存储芯片）就是通过I2C连接的。MyI2C_Start()、MyI2C_SendByte() 这些函数就是用软件模拟I2C协议的各个步骤。", true));

children.push(new Paragraph({ spacing: { before: 150 }, children: [] }));

// 7. FIFO
children.push(createHeading("7. FIFO — 先进先出缓冲区", HeadingLevel.HEADING_2));
children.push(createPara("FIFO 是 First In, First Out 的缩写，中文叫\"先进先出\"。", true));
children.push(createPara("通俗理解：FIFO 就像一根\"水管\"或者\"排队通道\"。数据从一端进去，从另一端出来，先进去的先出来，就像排队买票，先排的先买。", true));
children.push(createPara("为什么需要FIFO？", true));
children.push(createPara("想象一下：单片机的UART收到了一个字节的数据，但CPU正在忙别的事（比如在算数学题），没法马上处理。如果没有FIFO，下一个字节来了就会把上一个覆盖掉，数据就丢了。", true));
children.push(createPara("有了FIFO就不一样了：收到的数据先放进FIFO里排队，等CPU有空了再一个一个取出来处理。只要FIFO没满，数据就不会丢。", true));
children.push(createPara("关键概念：", true));
children.push(createPara("• FIFO深度：FIFO能存多少个数据。比如8级FIFO就是能存8个字节。", true));
children.push(createPara("• 空（Empty）：FIFO里没有数据了，读不出来了。", true));
children.push(createPara("• 满（Full）：FIFO装满了，再写进去会溢出（数据丢失）。", true));
children.push(createPara("• 阈值（Threshold）：可以设置一个阈值，当FIFO里的数据达到这个数量时，触发中断，提醒CPU\"快来取数据啦\"。", true));
children.push(createPara("项目中的例子：UART、SPI、I2C、ADC、DAC 这些外设都有FIFO。比如 DL_UART_fillTXFIFO() 就是往发送FIFO里塞数据，让硬件自动慢慢发出去，CPU可以去干别的事。", true));

children.push(new Paragraph({ children: [new PageBreak()] }));

// 8. PWM
children.push(createHeading("8. PWM — 脉冲宽度调制", HeadingLevel.HEADING_2));
children.push(createPara("PWM 是 Pulse Width Modulation 的缩写，中文叫\"脉冲宽度调制\"。", true));
children.push(createPara("通俗理解：PWM 就是通过快速开关来\"模拟\"出不同的电压或效果。就像你快速按手电筒开关，按得时间长、放得时间短，灯看起来就亮一些；按得时间短、放得时间长，灯看起来就暗一些。", true));
children.push(createPara("关键概念：", true));
children.push(createPara("• 周期（Period）：一个完整的\"开+关\"循环所用的时间。周期的倒数就是频率。比如周期是1ms，频率就是1000Hz。", true));
children.push(createPara("• 占空比（Duty Cycle）：高电平时间占整个周期的比例。比如周期1ms，高电平0.3ms，占空比就是30%。", true));
children.push(createPara("• 频率（Frequency）：每秒有多少个周期。频率要足够高（比如LED调光要100Hz以上），人眼才看不出闪烁。", true));
children.push(createPara("PWM的常见用途：", true));
children.push(createPara("• LED调光：占空比越大，灯越亮。", true));
children.push(createPara("• 电机调速：占空比越大，电机转得越快。", true));
children.push(createPara("• 蜂鸣器播放音调：改变PWM频率就能发出不同音高的声音。", true));
children.push(createPara("• 模拟DAC输出：加个滤波电路后，PWM可以模拟出不同的电压（占空比对应平均电压）。", true));
children.push(createPara("项目中的例子：TimerG6_PWM_RGB 模块就是用定时器产生PWM来控制RGB三色LED的亮度，通过改变三色的占空比就能混合出各种颜色。set_RGB(G, R, B) 就是设置三个通道的占空比。", true));

children.push(new Paragraph({ spacing: { before: 150 }, children: [] }));

// 9. 定时器
children.push(createHeading("9. Timer — 定时器", HeadingLevel.HEADING_2));
children.push(createPara("Timer 就是\"定时器\"，单片机里的\"闹钟\"和\"秒表\"。", true));
children.push(createPara("通俗理解：定时器就像一个自动数数的计数器，每来一个时钟脉冲就加1（或者减1）。数到你设定的值时，就触发一个中断——\"叮！时间到了！\"", true));
children.push(createPara("定时器的常见用途：", true));
children.push(createPara("• 定时中断：每隔固定时间做一件事。比如每隔1ms进一次中断，用来做系统滴答、按键扫描、任务调度。本项目的 TimerA1 就是100us进一次中断，用来计时。", true));
children.push(createPara("• 产生PWM：定时器可以自动翻转引脚电平，产生PWM信号。这就是上面说的PWM的硬件实现方式。", true));
children.push(createPara("• 输入捕获：测量外部信号的频率、脉宽。比如测一个方波信号的频率是多少。", true));
children.push(createPara("• 输出比较：到指定时间时改变引脚电平。", true));
children.push(createPara("TimerG 和 TimerA 的区别：", true));
children.push(createPara("• TimerG（General Purpose Timer）：通用定时器，功能基础，满足大部分定时和PWM需求。", true));
children.push(createPara("• TimerA（Advanced Timer）：高级定时器，功能更强，比如有死区控制、互补输出等，常用于电机控制。", true));
children.push(createPara("项目中的例子：TimerG0用来驱动LED和蜂鸣器，TimerG6/TimerA1用来产生RGB的PWM，TimerA1用来做100us的系统时基。", true));

children.push(new Paragraph({ spacing: { before: 150 }, children: [] }));

// 10. 中断
children.push(createHeading("10. Interrupt — 中断", HeadingLevel.HEADING_2));
children.push(createPara("Interrupt 就是\"中断\"，单片机中最重要的概念之一。", true));
children.push(createPara("通俗理解：中断就像你正在看书（主程序），突然电话响了（中断触发），你放下书去接电话（执行中断服务函数），接完电话回来继续看书（回到主程序继续执行）。", true));
children.push(createPara("为什么需要中断？", true));
children.push(createPara("如果没有中断，单片机要检测按键有没有按下，就得不停地去读引脚状态（叫\"轮询\"），就像你每隔几秒就看一眼手机有没有消息，很浪费时间。", true));
children.push(createPara("有了中断就不一样了：按键按下时自动触发中断，单片机立刻停下手里的事去处理按键，处理完再回来继续。效率高多了。", true));
children.push(createPara("关键概念：", true));
children.push(createPara("• 中断源（Interrupt Source）：什么能触发中断。比如GPIO电平变化、定时器计数到、UART收到数据、ADC转换完成，都可以触发中断。", true));
children.push(createPara("• 中断服务函数（ISR, Interrupt Service Routine）：中断触发后要执行的函数。名字通常是 XXX_IRQHandler。注意：中断服务函数要尽量短，快进快出，不要在里面做复杂计算或延时。", true));
children.push(createPara("• 中断优先级（Priority）：如果多个中断同时发生，优先级高的先处理。", true));
children.push(createPara("• 中断标志（Flag）：中断触发后会置一个标志位，处理完后要手动清除，否则会一直进中断。", true));
children.push(createPara("• NVIC：嵌套向量中断控制器，就是管理所有中断的\"总调度室\"。NVIC_EnableIRQ() 就是在NVIC里使能某个中断。", true));
children.push(createPara("项目中的例子：ADC转换完成后触发中断，在 ADC0_INST_IRQHandler 里设置 gCheckADC = true，主程序检测到这个标志就知道数据准备好了。定时器也是每隔固定时间进一次中断。", true));

children.push(new Paragraph({ spacing: { before: 150 }, children: [] }));

// 11. 补充：通信协议对比
children.push(createHeading("11. 补充：三种通信协议对比", HeadingLevel.HEADING_2));

// 对比表格
const compareRows = [];
const compareHeader = ["对比项", "UART", "SPI", "I2C"];
compareRows.push(new TableRow({
    children: compareHeader.map(text => new TableCell({
        borders,
        width: { size: 2250, type: WidthType.DXA },
        shading: { fill: "2B579A", type: ShadingType.CLEAR },
        margins: { top: 50, bottom: 50, left: 80, right: 80 },
        children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [new TextRun({ text, bold: true, color: "FFFFFF", size: 20 })]
        })]
    }))
}));

const compareData = [
    ["引脚数量", "2根（TX, RX）", "4根（SCK, MOSI, MISO, CS）", "2根（SCL, SDA）"],
    ["通信方式", "异步", "同步", "同步"],
    ["速度", "中等（一般~1Mbps）", "快（几十MHz）", "慢（100k~400kHz）"],
    ["收发模式", "全双工", "全双工", "半双工"],
    ["设备数量", "点对点（1对1）", "1主机多从机（靠CS线）", "1主机多从机（靠地址）"],
    ["应答机制", "无", "无", "有（ACK）"],
    ["典型用途", "调试打印、蓝牙/GPS模块", "显示屏、Flash、高速传感器", "传感器、EEPROM、RTC时钟"],
    ["复杂度", "简单", "中等", "稍复杂"],
];

compareData.forEach(row => {
    compareRows.push(new TableRow({
        children: row.map((text, i) => new TableCell({
            borders,
            width: { size: 2250, type: WidthType.DXA },
            shading: i === 0 ? { fill: "E8F0FE", type: ShadingType.CLEAR } : undefined,
            margins: { top: 40, bottom: 40, left: 80, right: 80 },
            children: [new Paragraph({
                children: [new TextRun({ text, size: 19, bold: i === 0 })]
            })]
        }))
    }));
});

children.push(new Table({
    width: { size: 9000, type: WidthType.DXA },
    columnWidths: [2250, 2250, 2250, 2250],
    rows: compareRows
}));

children.push(new Paragraph({ spacing: { before: 200 }, children: [] }));
children.push(createPara("记忆口诀：", true));
children.push(createPara("• 要和电脑打印调试 → 用 UART（串口）", true));
children.push(createPara("• 要高速传输、接显示屏/Flash → 用 SPI", true));
children.push(createPara("• 要接很多传感器、想省引脚 → 用 I2C", true));

// 创建文档
const doc = new Document({
    styles: {
        default: {
            document: {
                run: { font: "Microsoft YaHei", size: 22 }
            }
        },
        paragraphStyles: [
            {
                id: "Heading1",
                name: "Heading 1",
                basedOn: "Normal",
                next: "Normal",
                quickFormat: true,
                run: { size: 32, bold: true, font: "Microsoft YaHei", color: "2B579A" },
                paragraph: { spacing: { before: 300, after: 200 }, outlineLevel: 0 }
            },
            {
                id: "Heading2",
                name: "Heading 2",
                basedOn: "Normal",
                next: "Normal",
                quickFormat: true,
                run: { size: 26, bold: true, font: "Microsoft YaHei", color: "2B579A" },
                paragraph: { spacing: { before: 200, after: 150 }, outlineLevel: 1 }
            }
        ]
    },
    sections: [{
        properties: {
            page: {
                size: {
                    width: 11906,
                    height: 16838
                },
                margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
            }
        },
        headers: {
            default: new Header({
                children: [new Paragraph({
                    alignment: AlignmentType.RIGHT,
                    children: [new TextRun({ text: "MSPM0G3519 库函数速查手册", size: 18, color: "888888" })]
                })]
            })
        },
        footers: {
            default: new Footer({
                children: [new Paragraph({
                    alignment: AlignmentType.CENTER,
                    children: [
                        new TextRun({ text: "第 ", size: 18, color: "888888" }),
                        new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "888888" }),
                        new TextRun({ text: " 页", size: 18, color: "888888" })
                    ]
                })]
            })
        },
        children
    }]
});

// 生成文档
Packer.toBuffer(doc).then(buffer => {
    fs.writeFileSync("MSPM0G3519_库函数速查手册.docx", buffer);
    console.log("文档生成成功：MSPM0G3519_库函数速查手册.docx");
});
