#include "ti_msp_dl_config.h"
#include "KeyBoard/keyboard.h"

// ============================================================================
// 1. 硬件外设名称贴合定义
// ============================================================================
// 既然 SysConfig 没有生成 INST 宏，我们直接使用芯片底层寄存器基地址：DAC0
#define AUDIO_DAC_INST      DAC0                  

// 定时器实例，这里假设 SysConfig 生成了 TIMER_AUDIO_INST。
// 如果等下编译说不认识这个，你就把它改成底层名字，比如 TIMG0 或 TIMA0 等。
#define AUDIO_TIMER_INST    TIMER_AUDIO_INST      

// ============================================================================
// 2. 外部语音数据引用 
// ============================================================================
extern const unsigned char rawData[]; 

// 数组真实长度z
#define WELCOME_AUDIO_LEN   58322

// 播放控制全局变量
volatile uint32_t g_audio_index = 0;
volatile bool     g_is_playing  = false;

// ============================================================================
// 3. 音频播放控制 API
// ============================================================================

void Audio_Play_Welcome(void)
{
    g_audio_index = 0;
    g_is_playing  = true;
    
    // 启动 8kHz 采样定时器
    DL_TimerG_startCounter(AUDIO_TIMER_INST);
}

void Audio_Stop(void)
{
    g_is_playing = false;
    DL_TimerG_stopCounter(AUDIO_TIMER_INST);
    
    // 停止后输出中间偏置电压 (2048 对应约 1.65V)，防止喇叭有底噪或直流电流
    DL_DAC12_output12(AUDIO_DAC_INST, 2048);
}

// ============================================================================
// 4. 定时器中断服务函数 (8000Hz 频率触发)
// ============================================================================
void TIMER_AUDIO_INST_IRQHandler(void)
{
    switch (DL_TimerG_getPendingInterrupt(AUDIO_TIMER_INST)) {
        case DL_TIMER_IIDX_ZERO:
            if (g_is_playing) {
                if (g_audio_index < WELCOME_AUDIO_LEN) {
                    // 读取 8位 PCM 数据
                    uint8_t pcm_8bit = rawData[g_audio_index];
                    
                    // 左移 4 位，将 8位数据铺满 DAC 的 12位范围，保证音量最大
                    uint16_t dac_12bit = ((uint16_t)pcm_8bit) << 4;
                    
                    // 推送给 DAC
                    DL_DAC12_output12(AUDIO_DAC_INST, dac_12bit);
                    
                    g_audio_index++;
                } else {
                    Audio_Stop();
                }
            }
            break;
        default:
            break;
    }
}

// ============================================================================
// 5. 主程序
// ============================================================================
int main(void)
{
    SYSCFG_DL_init();

    // 开启定时器中断
    NVIC_EnableIRQ(TIMER_AUDIO_INST_INT_IRQN);

    // 初始化按键
    keyboard_init();

    // 上电默认偏置
    DL_DAC12_output12(AUDIO_DAC_INST, 2048);

    while (1) {
        char key = get_keyboard_value();

        if ((key == '1' || key == 1) && !g_is_playing) {
            Audio_Play_Welcome();
        }

        delay_cycles(320000); // 消抖延时
    }
}