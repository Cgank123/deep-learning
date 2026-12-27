# PyTorch 自动微分（autograd）学习笔记

> 来源：[Automatic Differentiation with torch.autograd](https://docs.pytorch.org/tutorials/beginner/basics/autogradqs_tutorial.html)
> 内容整理：页面核心章节 + `w.grad` / `b.grad` 与参数形状详解

---

## 1. autograd 是什么

`torch.autograd` 是 PyTorch 内置的**自动微分引擎**。训练神经网络时最常用的是反向传播：根据损失函数对参数的梯度调整模型权重。autograd 能自动计算计算图上任意节点的梯度。

页面中最小的一层神经网络示例：

```python
import torch

x = torch.ones(5)                          # 输入张量
y = torch.zeros(3)                         # 期望输出
w = torch.randn(5, 3, requires_grad=True)  # 待优化参数：权重矩阵
b = torch.randn(3, requires_grad=True)     # 待优化参数：偏置向量
z = torch.matmul(x, w) + b
loss = torch.nn.functional.binary_cross_entropy_with_logits(z, y)
```

要点：

- 参数张量通过 `requires_grad=True` 声明需要追踪梯度。
- 可以在创建时设置，也可以之后用 `x.requires_grad_(True)` 打开。

---

## 2. 张量、Function 与计算图

- 作用在张量上的每个操作都是一个 `Function` 对象：它知道**前向**怎么算、**反向**怎么求导。
- 反向传播函数的引用保存在张量的 `grad_fn` 属性中：

```python
print(z.grad_fn)      # <AddBackward0 object at ...>
print(loss.grad_fn)   # <BinaryCrossEntropyWithLogitsBackward0 object at ...>
```

- 这些对象组成一张**有向无环图（DAG）**：叶子是输入张量，根是输出张量。

---

## 3. 计算梯度

需要求的导数是给定 x、y 下的 `∂loss/∂w` 和 `∂loss/∂b`。调用 `loss.backward()` 后，从 `.grad` 取值：

```python
loss.backward()
print(w.grad)   # 形状 5×3
print(b.grad)   # 形状 3
```

两个关键限制：

1. 只有计算图的**叶子节点**且 `requires_grad=True`，才能读取 `.grad`；中间节点的梯度不保留。
2. 出于性能考虑，同一张图默认只能 `backward` 一次；需要多次反传时传入 `retain_graph=True`。

---

## 4. `w.grad` 和 `b.grad` 是什么

`w.grad` 和 `b.grad` 都是**梯度张量**，由 `loss.backward()` 自动填入，不用手动赋值。梯度张量与参数形状完全相同，每个位置存放损失函数对该参数的偏导数：

$$
\frac{\partial \text{loss}}{\partial w_{ij}}
$$

含义：这个权重稍微变大一点，loss 会怎么变。训练时优化器用这些梯度更新参数，如最朴素的梯度下降：

```python
w.data -= lr * w.grad   # 朝让 loss 减小的方向挪一步
b.data -= lr * b.grad
```

实际训练中由 `optimizer.step()` 完成，本质相同。

关键点：

- `b` 是偏置，`b.grad` 的每个分量对应一个输出维度。
- 只有 `requires_grad=True` 的叶子张量才会有 `.grad`。
- **梯度会累加**：多次 backward 后 `.grad` 是各次之和，所以每个训练 step 前要 `zero_grad()`。
- backward 之前 `.grad` 是 `None`。

---

## 5. 参数形状：`torch.randn(5, 3)` 的数字含义

`w = torch.randn(5, 3, requires_grad=True)` 中的 `5, 3` 是权重矩阵的**形状**（5 行 3 列，共 15 个可学习参数），对应：

| 张量 | 形状 | 含义 |
|------|------|------|
| `x` | (5,) | 输入特征，5 个特征维度 |
| `w` | (5, 3) | 5 个输入特征 × 3 个输出神经元 |
| `b` | (3,) | 每个输出神经元一个偏置 |
| `z` | (3,) | 输出，3 维 |
| `w.grad` | (5, 3) | 与 w 同形状的梯度 |
| `b.grad` | (3,) | 与 b 同形状的梯度 |

- 5 是输入维度：x 有 5 个特征，w 每一行对应一个输入特征。
- 3 是输出维度：x·w 得到 3 维输出 z，即这一层有 3 个神经元。
- `z = x@w + b` 就是一个最简单的线性层，等价于 `nn.Linear(5, 3)` 的手写版。

**为什么 w.grad 的 5 行相同，且每行等于 b.grad？** 因为示例里 x 全是 1：

- $\partial \text{loss}/\partial w_{ij} = (\partial \text{loss}/\partial z_j)\cdot x_i$，所有 $x_i=1$，每行相同；
- $\partial \text{loss}/\partial b_j = (\partial \text{loss}/\partial z_j)\cdot 1$，所以 b.grad 正好等于 w.grad 的任意一行。

w 和 b 是两类独立参数，都是模型要学的，所以都有 `.grad`，都要被优化器更新。

---

## 6. 关闭梯度跟踪

训练完成后只做前向推理，或者想冻结部分参数时，关闭梯度跟踪：

```python
with torch.no_grad():
    z = torch.matmul(x, w) + b
    print(z.requires_grad)   # False
```

等价写法：

```python
z = torch.matmul(x, w) + b
z_det = z.detach()
print(z_det.requires_grad)   # False
```

用途：

- 把网络中的某些参数**冻结**。
- 只做前向推理时**更快更省**（不构建计算图）。

---

## 7. 计算图的更多细节

- 前向传播时 autograd 同时做两件事：
  1. 执行操作，计算出结果张量；
  2. 把该操作的梯度函数记进 DAG。
- 对 DAG 的根调用 `.backward()` 后，反向阶段：
  1. 由各 `.grad_fn` 计算梯度；
  2. 按链式法则一路传播到叶子；
  3. 累加进各自张量的 `.grad`。
- **DAG 是动态重建的**：每次 `.backward()` 之后都会重新构图，因此模型里可以自由使用控制流，每次迭代都可以改变形状、大小和操作。

---

## 8. 可选阅读：张量梯度与雅可比积

标量损失直接求梯度。当输出是矢量函数 $\vec{y}=f(\vec{x})$ 时，PyTorch 计算的是**雅可比矩阵乘积** $v^T\cdot J$，而不是完整的雅可比矩阵：调用 `backward(v)` 传入与输出同形状的向量 `v` 即可。

```python
inp = torch.eye(4, 5, requires_grad=True)
out = (inp + 1).pow(2).t()

out.backward(torch.ones_like(out), retain_graph=True)   # 第一次
print(inp.grad)

out.backward(torch.ones_like(out), retain_graph=True)   # 第二次：梯度累加，变成 2 倍
print(inp.grad)

inp.grad.zero_()                                       # 清空梯度
out.backward(torch.ones_like(out), retain_graph=True)   # 归零后重算，恢复原值
print(inp.grad)
```

演示重点：

- **梯度是累加的**：连续第二次 backward 后 `inp.grad` 变成第一次的 2 倍。
- 想得到正确的梯度，需先清空 `.grad`（`zero_()`），实际训练中由优化器完成。
- 无参调用 `backward()` 等价于 `backward(torch.tensor(1.0))`，适用于标量输出，如训练时的 loss。

---

## 9. 速查表：常见操作与避坑

| 操作 | 作用 |
|------|------|
| `t.requires_grad_()` / `requires_grad=True` | 标记张量需要追踪梯度 |
| `t.grad_fn` | 查看该张量对应的反向函数 |
| `loss.backward()` | 反向传播，填充叶子张量的 `.grad` |
| `out.backward(v)` | 非标量输出：计算雅可比积 vᵀJ |
| `retain_graph=True` | 允许同一张图多次 backward |
| `t.grad.zero_()` / `optimizer.zero_grad()` | 清空梯度，避免累加 |
| `torch.no_grad()` | 块内关闭梯度跟踪 |
| `t.detach()` | 返回脱离计算图的新张量（requires_grad=False） |

避坑提醒：

- `.grad` 只有叶子且 `requires_grad=True` 才有。
- 忘记 `zero_grad` 会导致梯度累加，更新方向出错。
- 同一张图第二次 `backward` 不加 `retain_graph=True` 会报错。
- 只做推理/评估时记得 `no_grad()` 或 `detach()`，更省内存更快。

---

## 10. 一句话总结

> `requires_grad=True` 标记要追踪的参数 → 前向操作建 DAG 并记 `grad_fn` → `loss.backward()` 用链式法则把梯度累加到叶子张量的 `.grad`（形状与参数相同，每个元素是 loss 对该参数的偏导）→ 重复反向前先 `zero_grad`（可能还需要 `retain_graph=True`）→ 纯推理用 `torch.no_grad()` 或 `.detach()`。

延伸阅读：[Autograd Mechanics](https://docs.pytorch.org/docs/stable/notes/autograd.html)
