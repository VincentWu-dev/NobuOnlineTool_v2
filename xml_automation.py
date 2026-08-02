import time
import xml.etree.ElementTree as ET
from xml_automation_actions import VariableResolver, ActionDispatcher, ACTION_HANDLERS


class XmlAutomationEngine:
    def __init__(self, hwnd, auto, state_check, nobu_action, stop_event):
        self.hwnd = hwnd
        self.auto = auto
        self.state_check = state_check
        self.nobu_action = nobu_action
        self.stop_event = stop_event

        self.vars = VariableResolver()
        self.macros = {}
        self.states = {}
        self.current_state = None
        self.initial_state = None
        self.mode = None
        self.global_interval = 400
        self.loop_parent = None
        self._stopped = False
        self._goto_triggered = False
        self._event_callbacks = {}

        self.dispatcher = ActionDispatcher(self)

    def on(self, event_name, callback):
        self._event_callbacks[event_name] = callback

    def load(self, xml_path):
        tree = ET.parse(xml_path)
        root = tree.getroot()

        for param in root.findall('param'):
            name = param.attrib['name']
            default = param.attrib.get('default')
            t = param.attrib.get('type', 'string')
            if t == 'int':
                default = int(default) if default else 0
            elif t == 'bool':
                default = default.lower() == 'true' if default else False
            self.vars.set(name, default)

        macros_elem = root.find('macros')
        if macros_elem is not None:
            for macro in macros_elem.findall('macro'):
                self.macros[macro.attrib['name']] = macro

        loop_elem = root.find('loop')
        if loop_elem is not None:
            self.mode = 'loop'
            self.loop_parent = loop_elem
            if 'interval' in loop_elem.attrib:
                self.global_interval = int(loop_elem.attrib['interval'])
            return

        sm = root.find('statemachine')
        if sm is not None:
            self.mode = 'statemachine'
            self.initial_state = sm.attrib.get('initial')
            if 'global_interval' in sm.attrib:
                self.global_interval = int(sm.attrib['global_interval'])
            for state in sm.findall('state'):
                self.states[state.attrib['name']] = state
            self.current_state = self.initial_state
            return

        raise ValueError('XML 須包含 <loop> 或 <statemachine>')

    def run(self, **kwargs):
        for k, v in kwargs.items():
            self.vars.set(k, v)

        print(f'[XML引擎] 開始: {self.mode} 模式 ({self.global_interval}ms)')

        try:
            if self.mode == 'statemachine':
                self._run_statemachine()
            elif self.mode == 'loop':
                self._run_loop()
        except Exception as e:
            print(f'[XML引擎] 錯誤: {e}')
            import traceback
            traceback.print_exc()

        print('[XML引擎] 已停止')

    def _run_loop(self):
        while not self.stop_event.is_set() and not self._stopped:
            self._execute_children(self.loop_parent)
            if self.stop_event.is_set() or self._stopped:
                break
            time.sleep(self.global_interval / 1000)

    def _run_statemachine(self):
        last_state = None
        while not self.stop_event.is_set() and not self._stopped:
            if self.current_state not in self.states:
                print(f'[XML引擎] 狀態不存在: {self.current_state}')
                break

            if self.current_state != last_state:
                print(f'[XML引擎] 狀態: {self.current_state}')
                last_state = self.current_state

            state = self.states[self.current_state]

            self._goto_triggered = False
            self._execute_children(state)

            if self.stop_event.is_set() or self._stopped:
                break

            if not self._goto_triggered:
                self._check_transitions(state)

            time.sleep(self.global_interval / 1000)

    def _execute_children(self, parent):
        children = list(parent)
        i = 0
        while i < len(children):
            if self.stop_event.is_set() or self._stopped:
                return

            child = children[i]
            tag = child.tag

            if tag in ('if', 'if_not'):
                i = self._handle_if_branch(children, i, invert=(tag == 'if_not'))
            elif tag == 'else':
                i += 1
            elif tag == 'transition':
                i += 1
            else:
                self._dispatch_single_action(child)
                i += 1

    def _handle_if_branch(self, children, start_idx, invert=False):
        if_elem = children[start_idx]
        condition = self._evaluate_if_condition(if_elem)
        if invert:
            condition = not condition

        has_else = (start_idx + 1 < len(children) and children[start_idx + 1].tag == 'else')

        if condition:
            self._execute_children(if_elem)
            return start_idx + 2 if has_else else start_idx + 1
        else:
            if has_else:
                self._execute_children(children[start_idx + 1])
                return start_idx + 2
            return start_idx + 1

    def _dispatch_single_action(self, elem):
        handler = ACTION_HANDLERS.get(elem.tag)
        if handler:
            handler(self.dispatcher, elem)
        else:
            print(f'[XML引擎] 未知標籤: {elem.tag}')

    def find_image_with_roi(self, image_path, roi_str=None):
        if roi_str:
            parts = [self.vars.resolve(p) for p in roi_str.split(',')]
            x, y, w, h = tuple(int(p) for p in parts)
            return self.auto.find_image(self.hwnd, image_path, start_x=x, start_y=y, search_width=w, search_height=h)
        return self.auto.find_image(self.hwnd, image_path)

    def _evaluate_if_condition(self, elem):
        result = True

        if 'image' in elem.attrib:
            path = self.vars.resolve(elem.attrib['image'])
            result = result and (self.find_image_with_roi(path, elem.attrib.get('roi')) is not None)

        if 'var_enabled' in elem.attrib:
            name = elem.attrib['var_enabled']
            val = self.vars.get(name)
            result = result and bool(val) and val is not False

        if 'var_not' in elem.attrib:
            name = elem.attrib['var_not']
            val = self.vars.get(name)
            result = result and not (bool(val) and val is not False)

        return result

    def _check_transitions(self, state):
        for t in state.findall('transition'):
            target = self.vars.resolve(t.attrib.get('target', ''))
            cond = t.attrib.get('condition')

            if not cond:
                self.current_state = target
                return True

            if self._evaluate_transition_condition(t):
                self.current_state = target
                return True

        return False

    def _evaluate_transition_condition(self, t):
        cond = t.attrib.get('condition')

        if cond == 'image_found':
            path = self.vars.resolve(t.attrib['image'])
            return self.find_image_with_roi(path, t.attrib.get('roi')) is not None

        if cond == 'image_not_found':
            path = self.vars.resolve(t.attrib['image'])
            return self.find_image_with_roi(path, t.attrib.get('roi')) is None

        return False
