"""Telegram price and retry regressions; every external call is mocked."""
import html
import tempfile
import unittest
from collections import deque
from pathlib import Path
from unittest.mock import Mock, patch

import requests
from tg_bot import tg_calculator as bot
from config_manager import ConfigManager


class TelegramTests(unittest.TestCase):
    def setUp(self):
        bot.CHAT_HISTORY.clear()
        bot.STATE.clear()

    def quote(self, key, **options):
        index = next(i for i,s in enumerate(bot.SERVICES) if s['k']==key)
        return bot.quote_text({'sv':index,'size':17,**options})

    def test_r17_quotes_and_additional_services(self):
        self.assertIn('14 500 ₽',self.quote('pokraska',paint_type=0))
        self.assertIn('16 500 ₽',self.quote('pokraska',paint_type=1))
        turning=self.quote('protochka')
        self.assertIn('6 000 ₽',turning)
        self.assertIn('7 500 ₽',turning)
        self.assertIn('1 200 ₽',self.quote('pravka'))
        self.assertIn('от 700 ₽',self.quote('dimet'))
        self.assertIn('от 450 ₽',self.quote('remont'))
        self.assertIn('2 000 ₽ + шиномонтаж',self.quote('hanging'))

    def test_full_price_is_actual_file_and_safe_html(self):
        text=(bot.STUDIO_ROOT/'pricelist.txt').read_text(encoding='utf-8')
        self.assertEqual(html.unescape(bot.build_price_text()),text)
        calls=[]
        with patch.object(bot,'api',side_effect=lambda method,token,**kwargs: calls.append(kwargs) or {'ok':True}):
            bot.send(1,'fake',bot.build_price_text())
        self.assertGreater(len(calls),1)
        self.assertTrue(all(len(c['text'])<=3900 for c in calls))
        self.assertEqual(''.join(c['text'] for c in calls),bot.build_price_text())

    def test_standalone_fallback_has_current_prices(self):
        with tempfile.TemporaryDirectory() as directory, patch.object(bot,'STUDIO_ROOT',Path(directory)),patch.object(bot,'PROJECT_DIR',Path(directory)):
            text=bot.load_pricelist()
        for price in ('14 500 ₽','16 500 ₽','6 000 ₽','7 500 ₽','от 700 ₽','2 000 ₽ + шиномонтаж'):
            self.assertIn(price,text)
        self.assertNotIn('13 500₽',text)

    def test_retry_success_and_eight_message_history(self):
        cfg={'api_key':'fake','enabled':True,'base_url':'https://example.invalid','model':'fake'}
        response=Mock()
        response.json.return_value={'choices':[{'message':{
            'content':'<think>Стоп, сомневаюсь. </think>Стоимость уточним по диаметру диска.',
            'reasoning_content':'Внутреннее рассуждение не должно попасть клиенту.',
        }}]}
        bot.CHAT_HISTORY[1]=deque([('user' if i%2==0 else 'assistant',str(i)) for i in range(8)],maxlen=8)
        with patch.object(bot,'load_llm_config',return_value=cfg),patch.object(bot,'_post_llm',side_effect=[requests.Timeout(),response]) as post,patch.object(bot.time,'sleep') as sleep:
            answer=bot.ask_llm('Сколько стоит?',1)
        self.assertTrue(answer)
        self.assertEqual(post.call_count,2)
        sleep.assert_called_once_with(2)
        sent=post.call_args.args[2]['messages']
        self.assertEqual(len(sent),10)  # system + 8 history + current
        self.assertIn('14 500',sent[0]['content'])
        self.assertNotIn('7 280',sent[0]['content'])
        self.assertEqual(len(bot.CHAT_HISTORY[1]),8)

    def test_two_failures_return_empty_and_do_not_send(self):
        cfg={'api_key':'fake','enabled':True,'base_url':'https://example.invalid','model':'fake'}
        with patch.object(bot,'load_llm_config',return_value=cfg),patch.object(bot,'_post_llm',side_effect=requests.Timeout()) as post,patch.object(bot.time,'sleep'):
            self.assertEqual(bot.ask_llm('Вопрос',2),'')
        self.assertEqual(post.call_count,2)
        self.assertEqual(list(bot.CHAT_HISTORY[2]),[])
        with patch.object(bot,'ask_llm',return_value=''),patch.object(bot,'api'),patch.object(bot,'send') as send:
            bot.handle_message('fake',2,'Вопрос')
        send.assert_not_called()

    def test_llm_config_sources_exclude_local_kassa_copy(self):
        self.assertEqual(len(bot.LLM_CONFIG_FILES),2)
        self.assertNotIn(bot.STUDIO_ROOT/'kassa_desktop'/'config.json',bot.LLM_CONFIG_FILES)

    def test_relative_default_paths_are_config_relative(self):
        with tempfile.TemporaryDirectory() as directory:
            cfg=ConfigManager(Path(directory)/'config.json')
            self.assertFalse(Path(cfg.get('excel_path')).is_absolute())
            self.assertFalse(Path(cfg.get('excel.backup_dir')).is_absolute())
            self.assertEqual(cfg.excel_path,Path(directory).resolve()/'kassa_desktop'/'sample_studio.xlsx')
            self.assertEqual(cfg.backup_dir,Path(directory).resolve()/'backups')


if __name__=='__main__':
    unittest.main()
