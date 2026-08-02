import time
import re
from nobunaga_utils import NobunagaVKKey


class VariableResolver:
    def __init__(self):
        self._vars = {}

    def set(self, name, value):
        self._vars[name] = value

    def get(self, name, default=None):
        return self._vars.get(name, default)

    def resolve(self, text):
        if not isinstance(text, str) or '${' not in text:
            return text

        def _replace(match):
            expr = match.group(1).strip()
            return str(self._eval_expr(expr))

        return re.sub(r'\$\{([^}]+)\}', _replace, text)

    def _eval_expr(self, expr):
        expr = expr.strip()
        if expr in self._vars:
            return self._vars[expr]

        safe = expr
        for name, val in sorted(self._vars.items(), key=lambda x: -len(x[0])):
            if name in safe:
                safe = safe.replace(name, str(val))

        safe = safe.strip()
        if re.match(r'^[\d\s+\-*/()]+$', safe):
            return int(eval(safe, {'__builtins__': {}}, {}))

        raise ValueError(f'無法解析變數: {expr}')


def resolve_vk(key_name):
    try:
        return NobunagaVKKey[f'VK_{key_name}'].value
    except (KeyError, AttributeError):
        print(f'[XML] 未知按鍵: {key_name}')
        return 0


def resolve_roi(roi_str, resolver):
    parts = [resolver.resolve(p) for p in roi_str.split(',')]
    return tuple(int(p) for p in parts)


def parse_kwargs(kwargs_str, resolver):
    if not kwargs_str:
        return {}
    result = {}
    for part in kwargs_str.split(','):
        part = part.strip()
        if '=' not in part:
            continue
        key, value = part.split('=', 1)
        key = key.strip()
        value = resolver.resolve(value.strip())
        if value.lower() in ('true', 'false'):
            value = value.lower() == 'true'
        else:
            try:
                value = int(value)
            except ValueError:
                pass
        result[key] = value
    return result


class ActionDispatcher:
    def __init__(self, engine):
        self.engine = engine

    def send_key(self, elem):
        key = self.engine.vars.resolve(elem.attrib['key'])
        hold = int(self.engine.vars.resolve(elem.attrib.get('hold', '100')))
        vk = resolve_vk(key)
        self.engine.auto.send_key(self.engine.hwnd, vk, hold_time=hold / 1000)

    def find_click(self, elem):
        image = self.engine.vars.resolve(elem.attrib['image'])
        roi = elem.attrib.get('roi')
        if roi:
            x, y, w, h = resolve_roi(roi, self.engine.vars)
            self.engine.auto.find_image_click(self.engine.hwnd, image, start_x=x, start_y=y)
        else:
            self.engine.auto.find_image_click(self.engine.hwnd, image)

    def find_image(self, elem):
        image = self.engine.vars.resolve(elem.attrib['image'])
        roi = elem.attrib.get('roi')
        if roi:
            x, y, w, h = resolve_roi(roi, self.engine.vars)
            self.engine.auto.find_image(self.engine.hwnd, image, start_x=x, start_y=y, search_width=w, search_height=h)
        else:
            self.engine.auto.find_image(self.engine.hwnd, image)

    def sleep(self, elem):
        ms = int(self.engine.vars.resolve(elem.attrib['ms']))
        time.sleep(ms / 1000)

    def log(self, elem):
        text = self.engine.vars.resolve(elem.attrib['text'])
        print(f'[XML] {text}')

    def set_var(self, elem):
        name = elem.attrib['var']
        value = self.engine.vars.resolve(elem.attrib['value'])
        try:
            value = int(value)
        except ValueError:
            if value.lower() in ('true', 'false'):
                value = value.lower() == 'true'
        self.engine.vars.set(name, value)

    def call_python(self, elem):
        func = self.engine.vars.resolve(elem.attrib['func'])
        kwargs = parse_kwargs(elem.attrib.get('kwargs', ''), self.engine.vars)
        method = getattr(self.engine.nobu_action, func)
        method(self.engine.hwnd, self.engine.auto, **kwargs)

    def call_macro(self, elem):
        name = self.engine.vars.resolve(elem.attrib['name'])
        if name not in self.engine.macros:
            print(f'[XML] 巨集不存在: {name}')
            return
        macro = self.engine.macros[name]
        overrides = {}
        for k, v in elem.attrib.items():
            if k != 'name':
                overrides[k] = self.engine.vars.resolve(v)
                self.engine.vars.set(k, overrides[k])
        self.engine._execute_children(macro)
        for k in overrides:
            self.engine.vars._vars.pop(k, None)

    def do_goto(self, elem):
        target = self.engine.vars.resolve(elem.attrib['state'])
        self.engine.current_state = target
        self.engine._goto_triggered = True

    def do_break(self, elem):
        self.engine._stopped = True

    def do_stop(self, elem):
        self.engine._stopped = True

    def event(self, elem):
        name = elem.attrib['name']
        cb = self.engine._event_callbacks.get(name)
        if cb:
            cb()

    def repeat(self, elem):
        count = int(self.engine.vars.resolve(elem.attrib['count']))
        for _ in range(count):
            if self.engine.stop_event.is_set() or self.engine._stopped:
                return
            self.engine._execute_children(elem)

    def loop_until(self, elem):
        image = self.engine.vars.resolve(elem.attrib['image'])
        max_attempts = int(self.engine.vars.resolve(elem.attrib.get('max', '30')))
        interval = int(self.engine.vars.resolve(elem.attrib.get('interval', '500')))
        roi = elem.attrib.get('roi')
        for _ in range(max_attempts):
            if self.engine.stop_event.is_set() or self.engine._stopped:
                return
            if self.engine.find_image_with_roi(image, roi) is not None:
                return
            self.engine._execute_children(elem)
            time.sleep(interval / 1000)
        print(f'[XML] loop_until 達到最大次數: {image}')

    def ensure_image(self, elem):
        self.loop_until(elem)


ACTION_HANDLERS = {
    'send_key': lambda d, e: d.send_key(e),
    'find_click': lambda d, e: d.find_click(e),
    'find_image': lambda d, e: d.find_image(e),
    'sleep': lambda d, e: d.sleep(e),
    'log': lambda d, e: d.log(e),
    'set': lambda d, e: d.set_var(e),
    'call_python': lambda d, e: d.call_python(e),
    'call_macro': lambda d, e: d.call_macro(e),
    'goto': lambda d, e: d.do_goto(e),
    'break': lambda d, e: d.do_break(e),
    'event': lambda d, e: d.event(e),
    'repeat': lambda d, e: d.repeat(e),
    'loop_until': lambda d, e: d.loop_until(e),
    'ensure_image': lambda d, e: d.ensure_image(e),
    'stop': lambda d, e: d.do_stop(e),
}
